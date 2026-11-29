'use strict';

/**
 * GH #490 (internal tracker, tracker #370): families/replace-text.cjs's own
 * plan/classify/resolve/preDispatchCheck/lower/commandBody/verify/wholeTaskChecks -- offline, no
 * Bridge/DS needed (public Builder path, document-wide literal find/replace). Mirrors
 * docx-gh476-replace-text-tracked-family.test.cjs's own structure, the closest sibling family.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/replace-text.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');

const para = (text, runs) => ({ kind: 'paragraph', text, ...(runs ? { runs } : {}) });
const heading = (text, level = 1) => ({ kind: 'heading', level, text });
// trackedChangesListOf/pendingRevisionCarryAt (inventory.cjs) read `document.trackChanges` --
// NESTED under `document`, never a sibling of it on the primary observation.
const primaryOf = (blocks, changes = []) => ({ document: { trackChanges: { pendingRevisionCount: changes.length, allChanges: changes } }, blocks });
const withBlocks = (...blocks) => primaryOf(blocks);
const noteRefsOf = (footnote = 0, endnote = 0) => ({ footnote, endnote });

// ---- plan ---------------------------------------------------------------------------------------

test('plan: replace_text { find, replace } is accepted, occurrence defaults to \'all\', PRIMITIVE_INTEGRAL', () => {
  const r = fam.plan({ intent: 'replace_text', find: 'old', replace: 'new' }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'replace_text', find: 'old', replace: 'new', occurrence: 'all', preservationMode: 'PRIMITIVE_INTEGRAL' });
});

test('plan: an explicit numeric occurrence, a custom id and dependsOn pass through', () => {
  const r = fam.plan({ intent: 'replace_text', id: 'my-step', find: 'old', replace: 'new', occurrence: 2, dependsOn: ['s0'] }, 1);
  assert.equal(r.ok, true);
  assert.equal(r.operation.id, 'my-step');
  assert.equal(r.operation.occurrence, 2);
  assert.deepEqual(r.operation.dependsOn, ['s0']);
});

test('plan: RED CONTROL -- refuses an unsupported field (e.g. a caller-supplied selector/author would land here)', () => {
  for (const field of [{ selector: { text: 'x' } }, { author: 'someone' }]) {
    const r = fam.plan({ intent: 'replace_text', find: 'old', replace: 'new', ...field }, 2);
    assert.equal(r.ok, false);
    assert.match(r.detail, /field-unsupported/);
  }
});

test('plan: RED CONTROL -- refuses a missing/empty/wrong-type find', () => {
  for (const bad of [undefined, '', 5, null]) {
    const r = fam.plan({ intent: 'replace_text', find: bad, replace: 'new' }, 3);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /requires find/);
  }
});

test('plan: RED CONTROL -- refuses a missing/empty/wrong-type replace', () => {
  for (const bad of [undefined, '', 5, null]) {
    const r = fam.plan({ intent: 'replace_text', find: 'old', replace: bad }, 4);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /requires replace/);
  }
});

test('plan: RED CONTROL -- refuses find === replace (a no-op is not a change)', () => {
  const r = fam.plan({ intent: 'replace_text', find: 'same', replace: 'same' }, 5);
  assert.equal(r.ok, false);
  assert.match(r.detail, /find !== replace/);
});

test('plan: RED CONTROL -- refuses an invalid occurrence (not \'all\', not a positive integer)', () => {
  for (const bad of [0, -1, 1.5, 'first', true]) {
    const r = fam.plan({ intent: 'replace_text', find: 'old', replace: 'new', occurrence: bad }, 6);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /occurrence/);
  }
});

// ---- classify -------------------------------------------------------------------------------

test('classify: a unique occurrence, no guards triggered -> APPLY', () => {
  const primary = withBlocks(para('before old after'));
  primary.blocks[0].noteRefs = noteRefsOf();
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.totalOccurrences, 1);
});

test('classify: occurrences across MULTIPLE paragraphs (and a heading) are all found, document order', () => {
  const primary = withBlocks(para('one old two'), heading('old heading'), para('three old'));
  for (const b of primary.blocks) b.noteRefs = noteRefsOf();
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.totalOccurrences, 3);
  assert.deepEqual(r.evidence.targets.map(t => t.blockIndex), [0, 1, 2]);
});

test('classify: RED CONTROL -- a targeted paragraph holding a hyperlink refuses, OBSERVATION-level, named -- GH #490 U2 review (LIVE on prod /10): this guard MUST fire here, before dispatch, not only inside commandBody', () => {
  const primary = withBlocks(para('has old'));
  primary.blocks[0].hyperlinks = [{ text: 'old', url: 'https://example.invalid' }];
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-hyperlink-refused');
  assert.equal(r.evidence.blockIndex, 0);
});

test('classify: RED CONTROL -- an UNTARGETED paragraph holding a hyperlink does NOT refuse (only targeted paragraphs are checked)', () => {
  const primary = withBlocks(para('has old'), para('untouched, has a hyperlink but no find text'));
  primary.blocks[0].noteRefs = noteRefsOf();
  primary.blocks[1].hyperlinks = [{ text: 'x', url: 'https://example.invalid' }];
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
});

test('classify: a targeted paragraph with an EMPTY hyperlinks array (confirmed none) does NOT refuse', () => {
  const primary = withBlocks(para('has old'));
  primary.blocks[0].hyperlinks = [];
  primary.blocks[0].noteRefs = noteRefsOf();
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
});

test('classify: RED CONTROL -- a targeted paragraph holding a content control (inline includes inlineLvlSdt) refuses, OBSERVATION-level, named -- the SAME review fix as the hyperlink guard above', () => {
  const primary = withBlocks(para('has old'));
  primary.blocks[0].inline = ['inlineLvlSdt'];
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-content-control-refused');
  assert.equal(r.evidence.blockIndex, 0);
});

test('classify: RED CONTROL -- an UNTARGETED paragraph holding a content control does NOT refuse (only targeted paragraphs are checked)', () => {
  const primary = withBlocks(para('has old'), para('untouched, has a content control but no find text'));
  primary.blocks[0].noteRefs = noteRefsOf();
  primary.blocks[1].inline = ['inlineLvlSdt'];
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
});

test('classify: a targeted paragraph with inline carrying OTHER tags (not inlineLvlSdt) does NOT refuse on the content-control guard', () => {
  const primary = withBlocks(para('has old'));
  primary.blocks[0].inline = ['pgNum'];
  primary.blocks[0].noteRefs = noteRefsOf();
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
});

test('classify: RED CONTROL -- find not present anywhere -> FAIL_CLOSED, named', () => {
  const primary = withBlocks(para('nothing here'));
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-not-found');
});

test('classify: RED CONTROL -- occurrence exceeds the actual count -> FAIL_CLOSED, named, never clamped', () => {
  const primary = withBlocks(para('one old, two old'));
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 5 });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-occurrence-exceeds-count');
  assert.equal(r.evidence.totalOccurrences, 2);
});

test('classify: RED CONTROL -- a targeted paragraph with an unresolvable noteRefs field refuses, named', () => {
  const primary = withBlocks(para('has old'));
  primary.blocks[0].noteRefs = 'UNOBSERVABLE:no-read';
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-note-refs-unresolvable');
  assert.equal(r.evidence.blockIndex, 0);
});

test('classify: RED CONTROL -- a targeted paragraph holding a footnote/endnote reference refuses, named', () => {
  const primary = withBlocks(para('has old'));
  primary.blocks[0].noteRefs = noteRefsOf(1, 0);
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-note-reference-refused');
});

test('classify: RED CONTROL -- an UNTARGETED paragraph holding a footnote/endnote reference does NOT refuse (only targeted paragraphs are checked)', () => {
  const primary = withBlocks(para('has old'), para('untouched, has a note ref but no find text'));
  primary.blocks[0].noteRefs = noteRefsOf();
  primary.blocks[1].noteRefs = noteRefsOf(1, 0);
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'APPLY');
});

test('classify: RED CONTROL -- a targeted paragraph carrying a pending tracked revision refuses, named', () => {
  // pendingRevisionCarryAt (inventory.cjs) resolves a change's own block by matching its `value`
  // against EXACTLY ONE run's text, document-wide (locateChangeBlock) -- the block under test
  // needs a `.runs` entry whose text equals the pending change's own `value`, uniquely, AND the
  // SAME value must also appear in `trackChanges.textChanges.TextRem` (locateChangeBlock's own
  // `remValueCount` comes from THAT field, not from `allChanges` -- a separate, parallel field
  // the engine's own read side populates; omitting it leaves the match "ambiguous-or-absent").
  const primary = {
    document: { trackChanges: { pendingRevisionCount: 1, allChanges: [{ type: 'TextRem', author: 'A', authorSeq: 0, date: '2026-01-01', reviewedElement: null, value: 'DELETEDRUN' }], textChanges: { TextAdd: [], TextRem: [{ text: 'DELETEDRUN' }] } } },
    blocks: [para('has old', [{ text: 'DELETEDRUN' }])],
  };
  primary.blocks[0].noteRefs = noteRefsOf();
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-pending-revision-refused');
});

test('classify: RED CONTROL -- the tracked-changes list is unreadable on a targeted paragraph -> FAIL_CLOSED (fail-closed on uncertainty)', () => {
  const primary = { document: { trackChanges: undefined }, blocks: [para('has old')] };
  primary.blocks[0].noteRefs = noteRefsOf();
  const r = fam.classify(primary, { find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-pending-revision-unresolvable');
});

// ---- resolve / preDispatchCheck -------------------------------------------------------------

test('resolve: always ok, document-body-scope target (no selector) -- for a valid intent', () => {
  const r = fam.resolve({}, null, { operation: { intent: 'replace_text' } });
  assert.equal(r.ok, true);
  assert.deepEqual(r.target, { kind: 'document-body-scope' });
  assert.equal(r.ambiguity, null);
});

test('resolve: an unsupported intent / missing operation refuses INVALID_SELECTOR', () => {
  assert.equal(fam.resolve({}, null, {}).ambiguity, 'INVALID_SELECTOR');
  assert.equal(fam.resolve({}, null, { operation: { intent: 'accept_change' } }).ambiguity, 'INVALID_SELECTOR');
});

test('preDispatchCheck: always ok (the real check is inside commandBody, re-derived fresh)', () => {
  assert.deepEqual(fam.preDispatchCheck(), { ok: true });
});

// ---- lower / commandBody --------------------------------------------------------------------

test('lower: returns a callCommand with replace-text meta, no selector/author', () => {
  const r = fam.lower({ find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(r.kind, 'callCommand');
  assert.deepEqual(r.meta, { family: 'replace-text', action: 'replace', publicReceipt: true, find: 'old', replace: 'new', occurrence: 'all' });
  assert.equal(typeof r.body, 'string');
});

test('commandBody: splices EXACT_PARAGRAPH_LOOKUP\'s own holdsHyperlink/elementsOf (not reimplemented), never reuses a doc.Search()-style range past AddText, checks BOTH guards before ANY mutation', () => {
  const body = fam.commandBody('old', 'new', 'all');
  assert.match(body, /holdsHyperlink\(p\)/);
  assert.match(body, /elementsOf\(p\)\.some\(x => x\.kind === 'inlineLvlSdt'\)/);
  assert.match(body, /replace-text-hyperlink-refused/);
  assert.match(body, /replace-text-content-control-refused/);
  // PHASE 1 (both guard checks) must appear BEFORE PHASE 2's first mutating call (AddText)
  const phase1End = Math.max(body.indexOf('replace-text-hyperlink-refused'), body.indexOf('replace-text-content-control-refused'));
  assert.ok(phase1End < body.indexOf('.AddText('), 'both safety guards must run before the first AddText call');
  assert.match(body, /replace-text-not-found/);
  assert.match(body, /replace-text-occurrence-exceeds-count/);
  assert.match(body, /"old"/);
  assert.match(body, /"new"/);
});

test('commandBody: never returns a live engine object in its own diagnostic fields (every field in the literal return shape is a primitive-typed identifier, never `range`/`c`/`inserted`/`freshOld` themselves)', () => {
  const body = fam.commandBody('old', 'new', 'all');
  // the specific defect this guards against (U1f's own LIVE finding, #ref: write.result was
  // null on every case because the probe's own diagnostic objects embedded the live Range
  // instance itself, e.g. `{ range: c, ... }`) -- this family's own results push only
  // paragraphIndex/offset/reason/setPrOk (booleans/numbers/strings), never a bare `range`/`c` key.
  assert.doesNotMatch(body, /\brange:\s*(c|range)\b/);
  assert.doesNotMatch(body, /\binserted\s*[,}]/);
});

// ---- verify -------------------------------------------------------------------------------------

test('verifyPrimitive: ok when every targeted occurrence became replace, at its own recorded offset, and every other block is untouched', () => {
  const op = { find: 'old', replace: 'new', occurrence: 'all' };
  const before = { primary: withBlocks(para('one old two'), para('untouched')) };
  const after = { primary: withBlocks(para('one new two'), para('untouched')) };
  const r = fam.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('verifyPrimitive: occurrence: N changes ONLY the Nth occurrence, even within a block holding others', () => {
  const op = { find: 'old', replace: 'new', occurrence: 2 };
  const before = { primary: withBlocks(para('old one old two')) };
  const after = { primary: withBlocks(para('old one new two')) };
  const r = fam.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('verifyPrimitive: RED CONTROL -- occurrence: N that ALSO changes a different, untargeted occurrence fails', () => {
  const op = { find: 'old', replace: 'new', occurrence: 1 };
  const before = { primary: withBlocks(para('old one old two')) };
  const after = { primary: withBlocks(para('new one new two')) };
  const r = fam.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'replace-text-block-text-mismatch');
});

test('verifyPrimitive: RED CONTROL -- an untouched block that changed anyway fails (L3)', () => {
  const op = { find: 'old', replace: 'new', occurrence: 'all' };
  const before = { primary: withBlocks(para('one old'), para('stable')) };
  const after = { primary: withBlocks(para('one new'), para('CHANGED')) };
  const r = fam.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'replace-text-block-text-mismatch');
  assert.equal(r.evidence.mismatches[0].reason, 'untouched-block-changed');
});

test('verifyPrimitive: RED CONTROL -- find no longer present at its own recorded offset in the before snapshot fails (stale evidence, never trusted)', () => {
  const op = { find: 'old', replace: 'new', occurrence: 'all' };
  const before = { primary: withBlocks(para('one old two')) };
  const after = { primary: withBlocks(para('one new two')) };
  // verifyPrimitive re-derives targets from `before` -- if `before` itself does not contain the
  // target text where expected, the reconstruction must fail, never silently pass
  const tamperedBefore = { primary: withBlocks(para('one XXX two')) };
  const r = fam.verifyPrimitive(op, tamperedBefore, after);
  assert.equal(r.ok, false);
});

test('verifyPreservation: reuses verifyPrimitive\'s own result (PRIMITIVE_INTEGRAL)', () => {
  const op = { find: 'old', replace: 'new', occurrence: 'all' };
  const before = { primary: withBlocks(para('one old')) };
  const after = { primary: withBlocks(para('one new')) };
  assert.deepEqual(fam.verifyPreservation(op, before, after), fam.verifyPrimitive(op, before, after));
});

// ---- wholeTaskChecks / producedText -----------------------------------------------------------

test('wholeTaskChecks: occurrence \'all\' -- ok when find is gone everywhere and replace is present', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', find: 'old', replace: 'new', occurrence: 'all' }, { primary: withBlocks(para('one new two')) });
  assert.equal(checks.length, 2);
  assert.ok(checks.every(c => c.ok === true), JSON.stringify(checks));
});

test('wholeTaskChecks: occurrence \'all\' -- a VACUOUS pass when replace legitimately contains find', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', find: 'cat', replace: 'cats', occurrence: 'all' }, { primary: withBlocks(para('one cats two')) });
  assert.ok(checks[0].ok, 'find (cat) still textually present inside replace (cats) -- must be a vacuous pass, not a failure');
});

test('wholeTaskChecks: RED CONTROL, occurrence \'all\' -- find still present elsewhere (not contained in replace) fails the first check', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', find: 'old', replace: 'new', occurrence: 'all' }, { primary: withBlocks(para('one new two'), para('old leftover')) });
  assert.equal(checks[0].ok, false);
});

test('wholeTaskChecks: occurrence: N -- the weaker \'replace present somewhere\' check only', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', find: 'old', replace: 'new', occurrence: 1 }, { primary: withBlocks(para('one new'), para('old still here, untouched occurrence')) });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
});

test('producedText: returns replace', () => {
  assert.equal(fam.producedText({ replace: 'new text' }), 'new text');
});

// ---- INTENTS ------------------------------------------------------------------------------------

test('INTENTS is exactly [replace_text]', () => {
  assert.deepEqual([...fam.INTENTS], ['replace_text']);
});

// ---- schema (tested directly against DOCX_STEP_SCHEMAS_ALL, independent of the allowlist) -------

const problem = step => check(D.DOCX_STEP_SCHEMAS_ALL.replace_text, step, 'step');
const wellFormed = (over = {}) => ({ intent: 'replace_text', find: 'old', replace: 'new', ...over });

test('schema: a well-formed step passes, with and without occurrence', () => {
  assert.equal(problem(wellFormed()), null);
  assert.equal(problem(wellFormed({ occurrence: 'all' })), null);
  assert.equal(problem(wellFormed({ occurrence: 3 })), null);
  assert.equal(problem(wellFormed({ id: 'my-step' })), null);
});

test('schema: RED CONTROL -- a selector/author field at the step\'s own top level is refused (no selector on this intent at all)', () => {
  for (const key of ['selector', 'author', 'user']) {
    assert.notEqual(problem(wellFormed({ [key]: key === 'selector' ? { text: 'x' } : 'someone' })), null, key);
  }
});

test('schema: RED CONTROL -- missing/blank/wrong-type find or replace', () => {
  for (const over of [{ find: '' }, { find: 5 }, { replace: '' }, { replace: 5 }]) {
    assert.notEqual(problem(wellFormed(over)), null, JSON.stringify(over));
  }
});

test('schema: RED CONTROL -- occurrence must be \'all\' or a positive integer', () => {
  for (const bad of ['first', 0, -1, 1.5, true]) {
    assert.notEqual(problem(wellFormed({ occurrence: bad })), null, JSON.stringify(bad));
  }
});

test('schema: find === replace passes SCHEMA validation (the cross-field check lives in the planner, not the schema)', () => {
  assert.equal(problem(wellFormed({ find: 'same', replace: 'same' })), null);
});

test('schema: the intent is on DOCX_WRITE_ALLOWLIST (provisional, GH #490) and published in DOCX_STEP_SCHEMAS/DOCX_CONSTRAINTS', () => {
  const W = require('../../src/server/write-tools.cjs');
  assert.equal(W.DOCX_WRITE_ALLOWLIST.includes('replace_text'), true);
  assert.ok(D.DOCX_STEP_SCHEMAS.replace_text);
  assert.notEqual(D.DOCX_CONSTRAINTS.replace_text, undefined);
  assert.ok(D.DOCX_STEP_SCHEMAS_ALL.replace_text && D.DOCX_CONSTRAINTS_ALL.replace_text, 'still routed + coded');
});

test('schema: the GH #391 U2 hint for replace_text is GONE (dead code now that the intent is real) -- docxIntentRefusal resolves it via the allowlist, never via UNKNOWN_INTENT_HINTS', () => {
  assert.equal(D.docxIntentRefusal('replace_text', 0), null);
});

// ---- GH #490 U4b: lists and tables ----------------------------------------------------------------

const vm = require('node:vm');

const item = (text, extra = {}) => ({ text, hyperlinks: [], inline: [], noteRefs: noteRefsOf(), ...extra });
const cell = (texts, extra = {}) => ({ text: texts.join(' '), paragraphs: texts.length, simple: true, inline: [], paraFormats: texts.map(t => ({ text: t, format: {} })), ...extra });
const withRefs = b => ({ ...b, noteRefs: noteRefsOf() });
/** a paragraph, a 3-item list, a 2x2 table, a paragraph: 'old' x 1 | 1 2 0 | 1 0 2 1 | 2 = 10 occurrences, document order */
function structuredPrimary({ items, cells, blockCells, tables, changes = [] } = {}) {
  const itemList = items || [item('item A old'), item('item B old old'), item('item C plain')];
  const cellRows = cells || [[cell(['cell old']), cell(['cell plain'])], [cell(['cell old old']), cell(['cell old'])]];
  return {
    document: { trackChanges: { pendingRevisionCount: changes.length, allChanges: changes }, tables: tables || [{ rows: cellRows }] },
    blocks: [withRefs(para('pre old end')), { kind: 'list', ordered: true, items: itemList },
      { kind: 'table', rows: blockCells || cellRows.map(r => r.map(c => ({ text: c.text, span: 1, rowspan: 1 }))) }, withRefs(para('tail old and old'))],
  };
}
const OP = { find: 'old', replace: 'new', occurrence: 'all' };

test('U4b classify: a document with a list AND a table is no longer refused -- 10 occurrences in document order, across the list items and the cells', () => {
  const r = fam.classify(structuredPrimary(), OP);
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
  assert.equal(r.evidence.totalOccurrences, 10);
  assert.deepEqual(r.evidence.targets.map(t => t.blockIndex), [0, 1, 1, 1, 2, 2, 2, 2, 3, 3]);
  assert.deepEqual(r.evidence.targets.map(t => t.unitIndex), [0, 1, 2, 2, 4, 6, 6, 7, 8, 8]);
});

test('U4b paragraphUnits: paragraph | list items | cell paragraphs row-major, each cell\'s own paragraphs from paraFormats', () => {
  const two = cell(['first', 'second old']);
  const u = fam.paragraphUnits(structuredPrimary({ cells: [[two, cell(['b'])], [cell(['c']), cell(['d'])]] }));
  assert.equal(u.ok, true);
  assert.equal(u.structured, true);
  assert.deepEqual(u.units.map(x => x.kind), ['paragraph', 'list-item', 'list-item', 'list-item', 'cell-paragraph', 'cell-paragraph', 'cell-paragraph', 'cell-paragraph', 'cell-paragraph', 'paragraph']);
  assert.deepEqual(u.units.slice(4, 9).map(x => [x.row, x.col, x.para, x.text]), [[0, 0, 0, 'first'], [0, 0, 1, 'second old'], [0, 1, 0, 'b'], [1, 0, 0, 'c'], [1, 1, 0, 'd']]);
  assert.equal(fam.paragraphUnits({ blocks: [para('plain')] }).structured, false);
});

test('U4b classify: occurrence N is counted over the document-order units (the 5th is the first cell, the 4th the last list item hit)', () => {
  const r5 = fam.classify(structuredPrimary(), { ...OP, occurrence: 5 });
  assert.equal(r5.state, 'APPLY');
  assert.deepEqual(r5.evidence.targets, [{ unitIndex: 4, blockIndex: 2, offset: 5 }]);
  const r4 = fam.classify(structuredPrimary(), { ...OP, occurrence: 4 });
  assert.deepEqual(r4.evidence.targets.map(t => [t.unitIndex, t.blockIndex]), [[2, 1]]);
  assert.equal(fam.classify(structuredPrimary(), { ...OP, occurrence: 11 }).evidence.reason, 'replace-text-occurrence-exceeds-count');
});

test('U4b guards: a targeted LIST ITEM is checked with the same four guards; an untargeted one is not', () => {
  const bad = (extra, expected, find = 'old') => {
    const r = fam.classify(structuredPrimary({ items: [item('item A old', extra), item('item B plain'), item('item C plain')] }), { ...OP, find });
    assert.equal(r.state, 'FAIL_CLOSED', expected);
    assert.equal(r.evidence.reason, expected);
    assert.equal(r.evidence.blockIndex, 1);
    assert.equal(r.evidence.itemIndex, 0);
  };
  bad({ hyperlinks: [{ text: 'x' }] }, 'replace-text-hyperlink-refused');
  bad({ inline: ['inlineLvlSdt'] }, 'replace-text-content-control-refused');
  bad({ noteRefs: noteRefsOf(1, 0) }, 'replace-text-note-reference-refused');
  bad({ noteRefs: null }, 'replace-text-note-refs-unresolvable');
  // the same bad item, NOT targeted (occurrence 1 is the body paragraph) -> no refusal
  const untargeted = fam.classify(structuredPrimary({ items: [item('item A old', { hyperlinks: [{ text: 'x' }] }), item('item B plain'), item('item C plain')] }), { ...OP, occurrence: 1 });
  assert.equal(untargeted.state, 'APPLY');
});

test('U4b guards: a targeted CELL is checked from its observed cell (simple, inline); an untargeted cell is not', () => {
  const badCell = (extra, expected) => {
    const r = fam.classify(structuredPrimary({ cells: [[cell(['cell old'], extra), cell(['cell plain'])], [cell(['cell plain']), cell(['cell plain'])]] }), { ...OP, occurrence: 5 });
    assert.equal(r.state, 'FAIL_CLOSED', expected);
    assert.equal(r.evidence.reason, expected);
    assert.deepEqual([r.evidence.blockIndex, r.evidence.row, r.evidence.col], [2, 0, 0]);
  };
  badCell({ simple: false }, 'replace-text-cell-not-simple');
  badCell({ simple: undefined }, 'replace-text-cell-not-simple');
  badCell({ inline: null }, 'replace-text-cell-unobservable');
  badCell({ inline: ['inlineLvlSdt'] }, 'replace-text-content-control-refused');
  const untargeted = fam.classify(structuredPrimary({ cells: [[cell(['cell plain'], { simple: false }), cell(['cell plain'])], [cell(['cell old']), cell(['cell plain'])]] }), { ...OP, occurrence: 1 });
  assert.equal(untargeted.state, 'APPLY');
});

test('U4b guards: the pending-revision check runs for a targeted cell too (an unreadable list refuses, named, on the TABLE block)', () => {
  const primary = structuredPrimary();
  primary.document.trackChanges = undefined;
  const r = fam.classify(primary, { ...OP, occurrence: 5 });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-pending-revision-unresolvable');
  assert.equal(r.evidence.blockIndex, 2);
});

test('U4b: a table inside a table cell refuses the WHOLE step, named (even when the target is elsewhere)', () => {
  for (const nested of [[{ rows: [] }], 'UNOBSERVABLE:nested-depth-limit']) {
    const r = fam.classify(structuredPrimary({ cells: [[cell(['cell plain'], { nestedTables: nested }), cell(['x'])], [cell(['y']), cell(['z'])]] }), { ...OP, occurrence: 1 });
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'replace-text-nested-table-unsupported');
    assert.equal(r.evidence.blockIndex, 2);
  }
});

test('U4b: when the observation cannot account for the table, the step refuses with replace-text-traversal-mismatch', () => {
  const mm = (primary, detail) => { const r = fam.classify(primary, OP); assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'replace-text-traversal-mismatch'); assert.equal(r.evidence.detail, detail); };
  const noTables = structuredPrimary(); delete noTables.document.tables;
  mm(noTables, 'table-observation-unavailable');
  mm(structuredPrimary({ blockCells: [[{ text: 'a' }, { text: 'b' }]] }), 'table-grid-differs-from-block');
  mm(structuredPrimary({ blockCells: [[{ text: 'a' }, { text: 'b' }, { text: 'c' }], [{ text: 'd' }, { text: 'e' }]] }), 'table-grid-differs-from-block');
  mm(structuredPrimary({ cells: [[cell(['a', 'b'], { paraFormats: null }), cell(['c'])], [cell(['d']), cell(['e'])]] }), 'cell-paragraph-texts-unobservable');
  mm(structuredPrimary({ cells: [[cell(['a', 'b'], { paragraphs: 3 }), cell(['c'])], [cell(['d']), cell(['e'])]] }), 'cell-paragraph-texts-unobservable');
  const extraTable = structuredPrimary(); extraTable.document.tables.push({ rows: [[cell(['z'])]] });
  mm(extraTable, 'table-count-differs');
  // a gridAfter placeholder cell exists only in the block projection -> not a mismatch
  const placeholder = structuredPrimary({ blockCells: [[{ text: 'a' }, { text: 'b' }, { text: '', placeholder: true }], [{ text: 'c' }, { text: 'd' }]] });
  assert.equal(fam.classify(placeholder, OP).state, 'APPLY');
});

test('U4b CONTROL: a document without a list or a table behaves as before -- no vector in the target, the script carries none', () => {
  const plain = withBlocks(para('one old'), para('two old'));
  for (const b of plain.blocks) b.noteRefs = noteRefsOf();
  assert.equal(fam.classify(plain, OP).state, 'APPLY');
  const r = fam.resolve(plain, null, { operation: { intent: 'replace_text', ...OP } });
  assert.deepEqual(r.target, { kind: 'document-body-scope' });
  assert.match(fam.lower({ ...OP }, r.target).body, /EXPECTED = null/);
});

test('U4b resolve + lower: a structured document sends the per-paragraph occurrence vector, and lower puts it into the script', () => {
  const r = fam.resolve(structuredPrimary(), null, { operation: { intent: 'replace_text', ...OP } });
  assert.deepEqual(r.target, { kind: 'document-body-scope', expectedCounts: [1, 1, 2, 0, 1, 0, 2, 1, 2] });
  assert.match(fam.lower({ ...OP }, r.target).body, /EXPECTED = \[1,1,2,0,1,0,2,1,2\]/);
  assert.match(fam.lower({ ...OP }).body, /EXPECTED = null/);
  new vm.Script(`(function(){${fam.lower({ ...OP }, r.target).body}})`);
});

// the engine script against a recording fake: the walk order, the vector check, the nested refusal -- all BEFORE any write
const P = text => ({ GetClassType: () => 'paragraph', GetText: () => text, GetElementsCount: () => 0, GetElement: () => null });
const C = els => ({ GetElementsCount: () => els.length, GetElement: i => els[i] });
const T = rows => ({ GetClassType: () => 'table', GetRowsCount: () => rows.length, GetRow: r => ({ GetCellsCount: () => rows[r].length, GetCell: c => ({ GetContent: () => C(rows[r][c]) }) }) });
const runBody = (body, els) => vm.runInNewContext(`(function(){${body}})()`, { Api: { GetDocument: () => C(els) } });
const structuredEls = () => [P('pre old end'), P('item A old'), P('item B old old'), P('item C plain'), T([[[P('cell old')], [P('cell plain')]], [[P('cell old old')], [P('cell old')]]]), P('tail old and old')];

test('U4b commandBody: the walk descends the table row by row and cell by cell, in document order (the paragraph indexes it reaches are the observation\'s units)', () => {
  const r = runBody(fam.commandBody('old', 'new', 'all', [1, 1, 2, 0, 1, 0, 2, 1, 2]), structuredEls());
  // no Range on the fake: the mutation stage names each paragraph it reached, in order, and fails there -- nothing was written
  assert.equal(r.stage, 'PHASE2');
  assert.deepEqual([...new Set(r.results.map(x => x.paragraphIndex))], [0, 1, 2, 4, 6, 7, 8]);
  assert.equal(r.results.every(x => x.ok === false && x.reason === 'replace-text-target-not-found-by-position'), true);
});

test('U4b commandBody: a vector that does not match the engine walk refuses BEFORE any write, naming the first differing paragraph', () => {
  const wrongOrder = runBody(fam.commandBody('old', 'new', 'all', [1, 2, 1, 0, 1, 0, 2, 1, 2]), structuredEls());
  assert.deepEqual([wrongOrder.ok, wrongOrder.reason, wrongOrder.stage, wrongOrder.firstDifference], [false, 'replace-text-traversal-mismatch', 'DISCOVER', 1]);
  const skippedCell = runBody(fam.commandBody('old', 'new', 'all', [1, 1, 2, 0, 1, 0, 2, 1, 2]), [P('pre old end'), P('item A old'), P('item B old old'), P('item C plain'), T([[[P('cell old')], [P('cell plain')]], [[P('cell old old')]]]), P('tail old and old')]);
  assert.equal(skippedCell.reason, 'replace-text-traversal-mismatch');
  const shorter = runBody(fam.commandBody('old', 'new', 'all', [1, 1, 2, 0, 1, 0, 2, 1]), structuredEls());
  assert.equal(shorter.reason, 'replace-text-traversal-mismatch');
  assert.equal(shorter.expectedParagraphs, 8);
});

test('U4b commandBody: a table inside a table cell refuses before any write; a plain document (no vector) walks exactly as before', () => {
  const nested = runBody(fam.commandBody('old', 'new', 'all', null), [P('pre old'), T([[[P('cell'), T([[[P('inner old')]]])]]])]);
  assert.deepEqual([nested.ok, nested.reason, nested.stage], [false, 'replace-text-nested-table-unsupported', 'DISCOVER']);
  const plain = runBody(fam.commandBody('old', 'new', 'all', null), [P('one old'), P('two old')]);
  assert.deepEqual([...new Set(plain.results.map(x => x.paragraphIndex))], [0, 1]);
  assert.equal(runBody(fam.commandBody('zzz', 'new', 'all', null), [P('one old')]).reason, 'replace-text-not-found');
});

test('U4b verifyPrimitive: list items and cell paragraphs are checked unit by unit -- the exact occurrences changed, nothing else', () => {
  const before = { primary: structuredPrimary() };
  const afterOf = (items, cells) => ({ primary: structuredPrimary({ items, cells }) });
  const allNew = afterOf([item('item A new'), item('item B new new'), item('item C plain')], [[cell(['cell new']), cell(['cell plain'])], [cell(['cell new new']), cell(['cell new'])]]);
  allNew.primary.blocks[0] = withRefs(para('pre new end')); allNew.primary.blocks[3] = withRefs(para('tail new and new'));
  assert.equal(fam.verifyPrimitive(OP, before, allNew).ok, true, JSON.stringify(fam.verifyPrimitive(OP, before, allNew)));
  // the 5th occurrence (first cell) only
  const fifth = afterOf([item('item A old'), item('item B old old'), item('item C plain')], [[cell(['cell new']), cell(['cell plain'])], [cell(['cell old old']), cell(['cell old'])]]);
  assert.equal(fam.verifyPrimitive({ ...OP, occurrence: 5 }, before, fifth).ok, true);
  // RED: the 5th asked, but a list item changed too
  const stray = afterOf([item('item A new'), item('item B old old'), item('item C plain')], [[cell(['cell new']), cell(['cell plain'])], [cell(['cell old old']), cell(['cell old'])]]);
  const r1 = fam.verifyPrimitive({ ...OP, occurrence: 5 }, before, stray);
  assert.equal(r1.ok, false);
  assert.equal(r1.evidence.mismatches[0].kind, 'list-item');
  // RED: an untouched cell (token-free) changed anyway
  const touched = afterOf([item('item A new'), item('item B new new'), item('item C plain')], [[cell(['cell new']), cell(['CHANGED'])], [cell(['cell new new']), cell(['cell new'])]]);
  touched.primary.blocks[0] = withRefs(para('pre new end')); touched.primary.blocks[3] = withRefs(para('tail new and new'));
  const r2 = fam.verifyPrimitive(OP, before, touched);
  assert.equal(r2.ok, false);
  assert.equal(r2.evidence.mismatches.some(m => m.reason === 'untouched-block-changed' && m.kind === 'cell-paragraph'), true);
  // RED: the structure changed (a list item went missing)
  const lost = afterOf([item('item A new'), item('item B new new')], [[cell(['cell new']), cell(['cell plain'])], [cell(['cell new new']), cell(['cell new'])]]);
  const r3 = fam.verifyPrimitive(OP, before, lost);
  assert.equal(r3.ok, false);
  assert.equal(r3.evidence.reason, 'replace-text-paragraph-structure-changed');
  // RED: the table vanished (block count)
  const noTable = { primary: { ...allNew.primary, blocks: allNew.primary.blocks.filter(b => b.kind !== 'table') } };
  assert.equal(fam.verifyPrimitive(OP, before, noTable).evidence.reason, 'replace-text-block-count-changed');
});
