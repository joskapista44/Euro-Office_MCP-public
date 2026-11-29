'use strict';

/**
 * GH #499 U1 (tracker #370): replace_text's optional `scope` -- one paragraph | one heading's section | one table. Offline (no DS):
 * plan / classify / resolve / lower / the engine script against a recording fake / verify. The LIVE proof is
 * test/live/docx-gh499-u1-replace-text-scope-product.live.cjs.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fam = require('../../src/adapters/docx/families/replace-text.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');

const refs = { footnote: 0, endnote: 0 };
const para = text => ({ kind: 'paragraph', text, noteRefs: refs });
const heading = (text, level = 1) => ({ kind: 'heading', level, text, noteRefs: refs });
const cell = texts => ({ text: texts.join(' '), paragraphs: texts.length, simple: true, inline: [], paraFormats: texts.map(t => ({ text: t, format: {} })) });
const tableOf = cells => ({ kind: 'table', rows: cells.map(r => r.map(c => ({ text: c.text, span: 1, rowspan: 1 }))) });

// H1 Alpha | para | H2 Sub | para | H1 Beta | para | table 1 | para | table 2     ('old' everywhere)
const T1 = [[cell(['t1 old']), cell(['t1 plain'])], [cell(['t1 old old']), cell(['t1 x'])]];
const T2 = [[cell(['t2 old'])]];
const doc = () => ({
  document: { trackChanges: { pendingRevisionCount: 0, allChanges: [] }, tables: [{ rows: T1 }, { rows: T2 }] },
  blocks: [heading('Alpha old'), para('a1 old'), heading('Sub', 2), para('sub old old'), heading('Beta'), para('b1 old'), tableOf(T1), para('mid old'), tableOf(T2)],
});
// document-order paragraph units: 0 'Alpha old'(1) 1 'a1 old'(1) 2 'Sub'(0) 3 'sub old old'(2) 4 'Beta'(0) 5 'b1 old'(1) | t1: 6 'old'(1) 7 plain(0) 8 'old old'(2) 9 x(0) | 10 'mid old'(1) | t2: 11 (1)
const ALL = [1, 1, 0, 2, 0, 1, 1, 0, 2, 0, 1, 1];
const OPBASE = { id: 's0', intent: 'replace_text', find: 'old', replace: 'NEW', occurrence: 'all', preservationMode: 'PRIMITIVE_INTEGRAL' };
const op = (scope, extra = {}) => ({ ...OPBASE, ...(scope ? { scope } : {}), ...extra });

// ---- plan -----------------------------------------------------------------------------------------

test('plan: the three scope shapes pass through; no scope -> no scope key (the old operation, bajtra)', () => {
  for (const scope of [{ paragraph: { text: 'a1 old' } }, { section: { heading: 'Alpha old', level: 1 } }, { section: { heading: 'Sub' } }, { table: 2 }]) {
    const r = fam.plan({ intent: 'replace_text', find: 'old', replace: 'NEW', scope }, 0);
    assert.equal(r.ok, true, JSON.stringify(scope)); assert.deepEqual(r.operation.scope, scope);
  }
  assert.deepEqual(fam.plan({ intent: 'replace_text', find: 'old', replace: 'NEW' }, 0).operation, OPBASE);
});

test('plan RED: a malformed scope is refused named, before any dispatch', () => {
  for (const scope of [null, [], 'x', {}, { paragraph: { text: 'a' }, table: 1 }, { table: 0 }, { table: 1.5 }, { table: '1' }, { section: {} }, { section: { heading: ' ' } },
    { section: { heading: 'A', level: 0 } }, { section: { heading: 'A', extra: 1 } }, { paragraph: 'x' }, { page: 1 }]) {
    const r = fam.plan({ intent: 'replace_text', find: 'old', replace: 'NEW', scope }, 0);
    assert.equal(r.ok, false, JSON.stringify(scope)); assert.match(r.detail, /scope/);
  }
});

// ---- classify -------------------------------------------------------------------------------------

const hitsOf = (scope, extra) => { const r = fam.classify(doc(), op(scope, extra)); return r.state === 'APPLY' ? r.evidence.targets.map(t => t.unitIndex) : r; };

test('classify: no scope = the whole body as before (10 occurrences over the units); each scope counts ONLY inside its region', () => {
  assert.deepEqual(fam.classify(doc(), op(null)).evidence.totalOccurrences, ALL.reduce((a, b) => a + b, 0));
  assert.deepEqual(hitsOf({ paragraph: { text: 'a1 old' } }), [1]);
  assert.deepEqual(hitsOf({ paragraph: { text: 'sub old old' } }), [3, 3]);
  assert.deepEqual(hitsOf({ section: { heading: 'Sub' } }), [3, 3]);                       // up to the next heading of the same or a higher level
  assert.deepEqual(hitsOf({ section: { heading: 'Alpha old' } }), [0, 1, 3, 3]);           // its own paragraph + the nested H2 section
  assert.deepEqual(hitsOf({ section: { heading: 'Beta' } }), [5, 6, 8, 8, 10, 11]);        // lists/tables inside the section included
  assert.deepEqual(hitsOf({ table: 1 }), [6, 8, 8]);
  assert.deepEqual(hitsOf({ table: 2 }), [11]);
});

test('classify: `occurrence` counts INSIDE the scope (the 2nd occurrence of the table is NOT the document\'s 2nd)', () => {
  assert.deepEqual(hitsOf({ table: 1 }, { occurrence: 2 }), [8]);
  assert.deepEqual(hitsOf({ section: { heading: 'Beta' } }, { occurrence: 5 }), [10]);
  assert.equal(fam.classify(doc(), op({ table: 2 }, { occurrence: 2 })).evidence.reason, 'replace-text-occurrence-exceeds-count');
  assert.equal(fam.classify(doc(), op({ table: 2 }, { occurrence: 2 })).evidence.totalOccurrences, 1);
});

test('classify RED: an unresolvable scope / no hit inside it is a NAMED refusal (not a silent whole-document replace)', () => {
  const why = (scope, extra) => { const e = fam.classify(doc(), op(scope, extra)); return [e.state, e.evidence.reason, e.evidence.ambiguity]; };
  assert.deepEqual(why({ paragraph: { text: 'no such paragraph' } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why({ paragraph: { text: 'a1 old', contains: true, kind: 'heading' } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why({ paragraph: { text: 'old', contains: true } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'AMBIGUOUS']);
  assert.deepEqual(why({ section: { heading: 'No heading' } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why({ section: { heading: 'a1 old' } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);   // a paragraph is not a heading
  assert.deepEqual(why({ section: { heading: 'Sub', level: 1 } }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why({ table: 3 }), ['FAIL_CLOSED', 'replace-text-scope-unresolved', 'NOT_FOUND']);
  assert.deepEqual(why({ paragraph: { text: 'a1 old' } }, { find: 'zzz' }), ['FAIL_CLOSED', 'replace-text-not-found-in-scope', undefined]);
  assert.deepEqual(why({ section: { heading: 'Sub' } }, { find: 'a1' }), ['FAIL_CLOSED', 'replace-text-not-found-in-scope', undefined]);   // present in the document, NOT in the scope
});

test('classify: the unit guards apply to the SCOPED targets only (an out-of-scope hyperlink does not refuse)', () => {
  const d = doc(); d.blocks[1].hyperlinks = [{ url: 'x' }];                      // a1 old -- outside the Sub section
  assert.equal(fam.classify(d, op({ section: { heading: 'Sub' } })).state, 'APPLY');
  assert.equal(fam.classify(d, op({ paragraph: { text: 'a1 old' } })).evidence.reason, 'replace-text-hyperlink-refused');
});

// ---- resolve + lower ------------------------------------------------------------------------------

test('resolve + lower: a scope ALWAYS sends the per-paragraph vector (even without a list/table) and the paragraph range; no scope -> the old target and the old script, bajtra', () => {
  const r = fam.resolve(doc(), null, { operation: op({ table: 1 }) });
  assert.deepEqual(r.target, { kind: 'document-body-scope', expectedCounts: ALL, unitRange: [6, 10] });
  const plain = { blocks: [para('one old'), para('two old')] };
  const rp = fam.resolve(plain, null, { operation: op({ paragraph: { text: 'two old' } }) });
  assert.deepEqual(rp.target, { kind: 'document-body-scope', expectedCounts: [1, 1], unitRange: [1, 2] });
  const body = fam.lower(op({ table: 1 }), r.target).body;
  assert.match(body, /hits\.splice\(0, hits\.length, \.\.\.hits\.filter\(h => h\.paragraphIndex >= 6 && h\.paragraphIndex < 10\)\)/);
  new vm.Script(`(function(){${body}})`);
  const none = fam.resolve(plain, null, { operation: op(null) });
  assert.deepEqual(none.target, { kind: 'document-body-scope' });
  assert.equal(fam.lower(op(null), none.target).body.includes('splice'), false);
  assert.equal(fam.commandBody('old', 'NEW', 'all', null), fam.commandBody('old', 'NEW', 'all', null, null));
});

test('resolve: a scope that no longer resolves at dispatch time is INVALID_SELECTOR, nothing dispatched', () => {
  assert.equal(fam.resolve(doc(), null, { operation: op({ table: 9 }) }).ok, false);
});

// ---- the engine script ----------------------------------------------------------------------------

const P = text => { const st = { text }; return { st, GetClassType: () => 'paragraph', GetText: () => st.text, GetElementsCount: () => 0, GetElement: () => null }; };
const C = els => ({ GetElementsCount: () => els.length, GetElement: i => els[i] });
const Tb = rows => ({ GetClassType: () => 'table', GetRowsCount: () => rows.length, GetRow: r => ({ GetCellsCount: () => rows[r].length, GetCell: c => ({ GetContent: () => C(rows[r][c]) }) }) });
const run = (body, els) => vm.runInNewContext(`(function(){${body}})()`, { Api: { GetDocument: () => C(els) } });
const els = () => [P('Alpha old'), P('a1 old'), P('Sub'), P('sub old old'), P('Beta'), P('b1 old'), Tb([[[P('t1 old')], [P('t1 plain')]], [[P('t1 old old')], [P('t1 x')]]]), P('mid old'), Tb([[[P('t2 old')]]])];

test('engine: the scope narrows the hits BEFORE the count / occurrence; the vector is still checked against the whole walk first', () => {
  const E = els();
  const all = run(fam.commandBody('old', 'NEW', 'all', ALL, [6, 10]), E);
  // the fake engine cannot mutate (no Range API): it stops at PHASE 2, but the DISCOVER numbers are the scope's
  assert.equal(all.totalOccurrencesBefore, 3);
  assert.equal(run(fam.commandBody('old', 'NEW', 2, ALL, [6, 10]), E).totalOccurrencesBefore, 3);
  assert.equal(run(fam.commandBody('old', 'NEW', 4, ALL, [6, 10]), E).reason, 'replace-text-occurrence-exceeds-count');
  assert.equal(run(fam.commandBody('zzz', 'NEW', 'all', ALL.map(() => 0), [6, 10]), E).reason, 'replace-text-not-found');
  assert.equal(run(fam.commandBody('old', 'NEW', 'all', ALL.slice(1), [6, 10]), E).reason, 'replace-text-traversal-mismatch');
  assert.equal(run(fam.commandBody('old', 'NEW', 'all', ALL, [0, 0]), E).reason, 'replace-text-not-found');                       // an empty range
  assert.equal(run(fam.commandBody('old', 'NEW', 'all', ALL, null), E).totalOccurrencesBefore, 10);                                // no scope: the whole document
  assert.equal(JSON.stringify(run(fam.commandBody('old', 'NEW', 'all', ALL, [6, 10]), E)).includes('paragraphIndex":1,'), false);   // no result outside the range
});

// ---- verify ---------------------------------------------------------------------------------------

const after = (d, edits) => { const a = JSON.parse(JSON.stringify(d)); for (const [bi, text] of edits.blocks || []) a.blocks[bi].text = text; for (const [t, r, c, text] of edits.cells || []) { a.document.tables[t].rows[r][c] = { ...a.document.tables[t].rows[r][c], text, paraFormats: [{ text, format: {} }] }; a.blocks[[6, 8][t]].rows[r][c].text = text; } return a; };

test('verify: a scoped replace changes ONLY the scope; an out-of-scope change (or a whole-document replace) is a mismatch', () => {
  const o = op({ table: 1 });
  const good = after(doc(), { cells: [[0, 0, 0, 't1 NEW'], [0, 1, 0, 't1 NEW NEW']] });
  assert.equal(fam.verifyPrimitive(o, { primary: doc() }, { primary: good }).ok, true);
  const leaked = after(good, { blocks: [[1, 'a1 NEW']] });                       // the same text OUTSIDE the table was replaced too
  const bad = fam.verifyPrimitive(o, { primary: doc() }, { primary: leaked });
  assert.equal(bad.ok, false); assert.equal(bad.evidence.mismatches[0].reason, 'untouched-block-changed');
  const unchanged = fam.verifyPrimitive(o, { primary: doc() }, { primary: doc() });
  assert.equal(unchanged.ok, false);
  // occurrence 2 inside the table: only the 2nd occurrence (the first of 't1 old old'... document order 1,2,3 -> 2nd = first 'old' of the second cell)
  const o2 = op({ table: 1 }, { occurrence: 2 });
  assert.equal(fam.verifyPrimitive(o2, { primary: doc() }, { primary: after(doc(), { cells: [[0, 1, 0, 't1 NEW old']] }) }).ok, true);
  assert.equal(fam.verifyPrimitive(o2, { primary: doc() }, { primary: good }).ok, false);
});

test('wholeTaskChecks: with a scope the "every occurrence is gone" check is NOT made (the text legitimately remains outside); without one it is, as before', () => {
  const finalObs = { primary: { blocks: [para('a1 old'), para('NEW here')] } };
  assert.equal(fam.wholeTaskChecks(op({ table: 1 }), finalObs).every(c => c.ok), true);
  assert.equal(fam.wholeTaskChecks(op(null), finalObs).every(c => c.ok), false);
});

// ---- the product schema ---------------------------------------------------------------------------

test('schema: replace_text accepts the three scope shapes and refuses a malformed one pre-dispatch', () => {
  const problem = scope => check(D.DOCX_STEP_SCHEMAS_ALL.replace_text, { intent: 'replace_text', find: 'old', replace: 'NEW', ...(scope !== undefined ? { scope } : {}) }, 'step');
  for (const scope of [undefined, { paragraph: { text: 'a1 old' } }, { paragraph: { sectionHeading: 'Alpha', paragraphOrdinal: 2 } }, { section: { heading: 'Sub', level: 2 } }, { table: 2 }]) {
    assert.equal(problem(scope), null, JSON.stringify(scope));
  }
  for (const scope of [{}, { table: 0 }, { table: 'x' }, { section: {} }, { section: { heading: 'A', foo: 1 } }, { paragraph: { text: 'a', foo: 1 } }, { table: 1, paragraph: { text: 'a' } }, 'x']) {
    assert.notEqual(problem(scope), null, JSON.stringify(scope));
  }
});

// GH #499 U1 v2 (LIVE run1 finding 2): the scoped replacement lands ONLY in table cells / list items -- no paragraph BLOCK holds it. `wholeTaskChecks` read the blocks'
// own text only, so every table-scope case failed the whole-task verification although the texts were right.
test('wholeTaskChecks: a replacement that exists ONLY in a table cell (no body block holds it) is PRESENT -- the check reads the paragraph UNITS, not just the blocks', () => {
  const T1A = [[cell(['t1 NEW']), cell(['t1 plain'])], [cell(['t1 NEW NEW']), cell(['t1 x'])]];
  const finalDoc = { document: { trackChanges: { pendingRevisionCount: 0, allChanges: [] }, tables: [{ rows: T1A }, { rows: T2 }] },
    blocks: [heading('Alpha old'), para('a1 old'), heading('Sub', 2), para('sub old old'), heading('Beta'), para('b1 old'), tableOf(T1A), para('mid old'), tableOf(T2)] };
  for (const o of [op({ table: 1 }), op({ table: 1 }, { occurrence: 2 }), op({ section: { heading: 'Beta' } }, { occurrence: 4 })]) {
    assert.equal(fam.wholeTaskChecks(o, { primary: finalDoc }).every(c => c.ok), true, JSON.stringify(o.scope) + o.occurrence);
  }
  // NEG: the replacement is nowhere (not in a block, not in a cell) -> still not ok
  assert.equal(fam.wholeTaskChecks(op({ table: 1 }), { primary: doc() }).every(c => c.ok), false);
  // a list item counts the same way
  const listDoc = { document: { trackChanges: { pendingRevisionCount: 0, allChanges: [] } }, blocks: [para('x'), { kind: 'list', ordered: true, items: [{ text: 'item NEW', noteRefs: refs, hyperlinks: [], inline: [] }] }] };
  assert.equal(fam.wholeTaskChecks(op({ paragraph: { text: 'x' } }), { primary: listDoc }).every(c => c.ok), true);
});
