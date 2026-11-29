'use strict';

/**
 * GH #423 U1: families/cross-reference-insert.cjs -- plan / classify / resolve / lower / the engine script (against a recording fake) / verify / wholeTaskChecks, and the product step
 * schema. Offline. The LIVE proof is test/live/docx-gh423-insert-cross-reference-product.live.cjs.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fam = require('../../src/adapters/docx/families/cross-reference-insert.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

const refs = { footnote: 0, endnote: 0 };
const para = (text, extra = {}) => ({ kind: 'paragraph', text, noteRefs: refs, ...extra });
const heading = (text, level = 1) => ({ kind: 'heading', level, text, noteRefs: refs });
const doc = (blocks, bookmarks) => ({ blocks, document: { trackChanges: { pendingRevisionCount: 0, allChanges: [] }, bookmarks } });
const BM = [{ name: 'MyBookmark', text: 'target words' }, { name: '_Ref123', text: 'hidden target' }];
const base = () => doc([heading('Chapter One'), para('target words here'), para('host paragraph'), heading('Chapter Two', 2), para('another')], BM);
const STEP = { intent: 'insert_cross_reference', selector: { text: 'host paragraph' }, target: { bookmark: 'MyBookmark' }, type: 'text' };
const plan = (extra = {}) => fam.plan({ ...STEP, ...extra }, 0);
const op = (extra = {}) => plan(extra).operation;

// ---- plan -----------------------------------------------------------------------------------------

test('plan: the minimal step is accepted with its defaults (position end, link true); every field is carried', () => {
  const r = plan();
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'insert_cross_reference', selector: { text: 'host paragraph' }, position: 'end', refTarget: { bookmark: 'MyBookmark' }, type: 'text', link: true, preservationMode: 'PRIMITIVE_INTEGRAL' });
  const h = op({ id: 'x', target: { heading: { text: 'Chapter One', level: 1 } }, type: 'pageNumber', link: false, position: 'end', dependsOn: ['s0'] });
  assert.deepEqual([h.id, h.refTarget, h.type, h.link, h.dependsOn], ['x', { heading: { text: 'Chapter One', level: 1 } }, 'pageNumber', false, ['s0']]);
});

test('plan RED: every malformed shape is refused named, nothing planned', () => {
  const bad = [
    [{ selector: undefined }, /selector/], [{ selector: { text: ' ' } }, /selector/], [{ selector: { text: 'a', extra: 1 } }, /selector/],
    [{ position: 'start' }, /position/], [{ type: 'paraNum' }, /type/], [{ type: 'footnoteNum' }, /type/], [{ type: undefined }, /type/], [{ link: 'yes' }, /link/],
    [{ target: undefined }, /target/], [{ target: {} }, /target/], [{ target: { bookmark: 'a', heading: { text: 'b' } } }, /target/], [{ target: { footnote: 1 } }, /target/], [{ target: { endnote: 1 } }, /target/],
    [{ target: { bookmark: '1bad' } }, /bookmark/], [{ target: { bookmark: 'has space' } }, /bookmark/], [{ target: { bookmark: 'x'.repeat(41) } }, /bookmark/],
    [{ target: { heading: {} } }, /heading/], [{ target: { heading: { text: 'a', level: 0 } } }, /heading/], [{ target: { heading: { text: 'a', extra: 1 } } }, /heading/],
    [{ author: 'x' }, /field-unsupported/],
  ];
  for (const [extra, re] of bad) { const r = fam.plan({ ...STEP, ...extra }, 0); assert.equal(r.ok, false, JSON.stringify(extra)); assert.match(r.detail, re, JSON.stringify(extra)); }
});

// ---- schema ---------------------------------------------------------------------------------------

test('schema: the product step schema accepts the released shapes and refuses the rest pre-dispatch', () => {
  const problem = s => check(D.DOCX_STEP_SCHEMAS.insert_cross_reference, s, 'step');
  for (const s of [STEP, { ...STEP, target: { heading: { text: 'Chapter One' } }, type: 'pageNumber', link: false, position: 'end' }, { ...STEP, type: 'aboveBelow' }, { ...STEP, id: 'a', target: { bookmark: '_Ref123' } }]) assert.equal(problem(s), null, JSON.stringify(s));
  for (const s of [{ ...STEP, type: 'paraNum' }, { ...STEP, type: undefined }, { ...STEP, target: { footnote: 1 } }, { ...STEP, target: {} }, { ...STEP, target: { bookmark: 'a', heading: { text: 'b' } } }, { ...STEP, position: 'start' },
    { ...STEP, selector: { text: '' } }, { ...STEP, target: { bookmark: 'bad name' } }, { ...STEP, extra: 1 }, { ...STEP, link: 'x' }, { intent: 'insert_cross_reference', type: 'text', target: { bookmark: 'a' } }]) assert.notEqual(problem(s), null, JSON.stringify(s));
});

test('registration: the planner routes the intent to this family; the allowlists and the schema tables carry it', () => {
  const planned = planOperations({ steps: [STEP] });
  assert.equal(planned.ok, true, planned.detail);
  assert.equal(planned.operations[0].intent, 'insert_cross_reference');
  assert.ok(D.DOCX_STEP_SCHEMAS.insert_cross_reference && D.DOCX_STEP_SCHEMAS_ALL.insert_cross_reference && D.DOCX_CONSTRAINTS.insert_cross_reference);
  assert.equal(D.docxIntentRefusal('insert_cross_reference', 0), null);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [STEP] } }).ok, true);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ ...STEP, type: 'paraNum' }] } }).ok, false);
});

// ---- classify -------------------------------------------------------------------------------------

const why = (primary, o) => { const r = fam.classify(primary, o); return [r.state, r.evidence.reason]; };

test('classify: a bookmark target / a heading target on an existing host APPLY, with the expected result named', () => {
  const r = fam.classify(base(), op());
  assert.equal(r.state, 'APPLY'); assert.deepEqual(r.evidence.expected, { kind: 'text', text: 'target words' });
  assert.deepEqual(fam.classify(base(), op({ type: 'pageNumber' })).evidence.expected, { kind: 'page' });
  assert.deepEqual(fam.classify(base(), op({ type: 'aboveBelow' })).evidence.expected, { kind: 'aboveBelow' });
  const h = fam.classify(base(), op({ target: { heading: { text: 'Chapter One' } } }));
  assert.equal(h.state, 'APPLY'); assert.deepEqual(h.evidence.expected, { kind: 'text', text: 'Chapter One' });
  assert.equal(fam.classify(base(), op({ target: { heading: { text: 'Chapter Two', level: 2 } } })).state, 'APPLY');
  assert.equal(fam.classify(base(), op({ target: { bookmark: '_Ref123' } })).state, 'APPLY');
});

test('classify RED: a missing / ambiguous host, a missing bookmark / heading, a duplicate heading text, unreadable bookmarks -> FAIL_CLOSED named, before any dispatch', () => {
  assert.deepEqual(why(base(), op({ selector: { text: 'no such paragraph' } })), ['FAIL_CLOSED', 'insert_cross_reference-host-not-found']);
  assert.deepEqual(why(doc([para('same'), para('same')], BM), op({ selector: { text: 'same' } })), ['FAIL_CLOSED', 'insert_cross_reference-host-ambiguous']);
  assert.deepEqual(why(base(), op({ target: { bookmark: 'NoSuchBookmark' } })), ['FAIL_CLOSED', 'insert_cross_reference-target-not-found']);
  assert.deepEqual(why(doc(base().blocks, null), op()), ['FAIL_CLOSED', 'insert_cross_reference-bookmarks-unreadable']);
  assert.deepEqual(why(doc(base().blocks, [...BM, { name: 'MyBookmark', text: 'x' }]), op()), ['FAIL_CLOSED', 'insert_cross_reference-target-ambiguous']);
  assert.deepEqual(why(base(), op({ target: { heading: { text: 'No such heading' } } })), ['FAIL_CLOSED', 'insert_cross_reference-target-not-found']);
  assert.deepEqual(why(base(), op({ target: { heading: { text: 'Chapter One', level: 2 } } })), ['FAIL_CLOSED', 'insert_cross_reference-target-not-found']);
  assert.deepEqual(why(base(), op({ target: { heading: { text: 'target words here' } } })), ['FAIL_CLOSED', 'insert_cross_reference-target-not-found']);     // a paragraph is not a heading
  assert.deepEqual(why(doc([heading('Dup'), heading('Dup', 2), para('host paragraph')], BM), op({ target: { heading: { text: 'Dup' } } })), ['FAIL_CLOSED', 'insert_cross_reference-target-ambiguous']);
  assert.deepEqual(why(doc([heading('Chapter One'), para('Chapter One'), para('host paragraph')], BM), op({ target: { heading: { text: 'Chapter One' } } })), ['FAIL_CLOSED', 'insert_cross_reference-heading-text-not-unique']);
});

test('classify: a list item is a valid host; the host may be the heading itself', () => {
  const withList = doc([para('intro'), { kind: 'list', ordered: false, items: [{ text: 'list host', noteRefs: refs, hyperlinks: [], inline: [] }] }], BM);
  assert.equal(fam.classify(withList, op({ selector: { text: 'list host' } })).state, 'APPLY');
  assert.equal(fam.classify(base(), op({ selector: { text: 'Chapter Two' } })).state, 'APPLY');
});

// ---- resolve + lower ------------------------------------------------------------------------------

test('resolve: the host target; a host that vanished is NOT_FOUND / AMBIGUOUS, nothing dispatched', () => {
  assert.deepEqual(fam.resolve(base(), null, { operation: op() }).target, { kind: 'cross-reference-host', hostText: 'host paragraph' });
  assert.equal(fam.resolve(base(), null, { operation: op({ selector: { text: 'gone' } }) }).ambiguity, 'NOT_FOUND');
  assert.equal(fam.resolve(base(), null, { operation: { intent: 'rewrite_paragraph' } }).ambiguity, 'INVALID_SELECTOR');
});

test('lower: a callCommand with plain meta; the script compiles; the mapping of the product type to the public string is exact', () => {
  const l = fam.lower(op());
  assert.equal(l.kind, 'callCommand'); assert.equal(l.meta.family, 'cross-reference-insert'); assert.equal(l.meta.publicReceipt, true);
  new vm.Script(`(function(){${l.body}})`);
  new vm.Script(`(function(){${fam.lower(op({ target: { heading: { text: 'Chapter One' } }, type: 'pageNumber' })).body}})`);
  assert.deepEqual(fam.API_TYPE, { text: 'text', pageNumber: 'pageNum', aboveBelow: 'aboveBelow' });
  assert.match(fam.lower(op({ type: 'pageNumber' })).body, /"type":"pageNum"/);
  assert.match(fam.lower(op({ type: 'pageNumber' })).body, /"refresh":true/);
  assert.match(fam.lower(op({ type: 'text' })).body, /"refresh":false/);
  assert.match(fam.lower(op({ link: false })).body, /"link":false/);
});

// ---- the engine script ----------------------------------------------------------------------------

const mkPara = (text, calls, opts = {}) => { let cur = text; return ({
  GetClassType: () => 'paragraph', GetText: () => cur, GetElementsCount: () => 0, GetElement: () => null,
  GetRange: (a, b) => { calls.push(['range', a, b]); return { Select: () => { calls.push(['select']); return opts.sel === undefined ? true : opts.sel; } }; },
  AddBookmarkCrossRef: (...a) => { calls.push(['bookmark', text, ...a]); const ok = opts.bm === undefined ? true : opts.bm; if (ok === true) cur += '0'; return ok; },
  AddHeadingCrossRef: (...a) => { calls.push(['heading', text, a[0], a[1] && a[1].__text, a[2]]); const ok = opts.hd === undefined ? true : opts.hd; if (ok === true) cur += '0'; return ok; },
}); };
const mkDoc = (paras, names, log) => ({ GetElementsCount: () => paras.length, GetElement: i => paras[i], GetAllBookmarksNames: () => names, UpdateAllFields: (bySel) => { log.push('refresh:' + bySel); return true; }, RemoveSelection: () => { log.push('deselect'); } });
const exec = (o, paras, names, log) => vm.runInNewContext(`(function(){${fam.lower(o).body}})()`, { Api: { GetDocument: () => mkDoc(paras, names, log) } });

test('engine: a bookmark target -> AddBookmarkCrossRef(type, name, link) on the host, no refresh for text/aboveBelow, the refresh for the page number', () => {
  const calls = []; const log = [];
  const paras = [mkPara('target words here', calls), mkPara('host paragraph', calls)];
  const r1 = exec(op(), paras, ['MyBookmark'], log);
  assert.equal(r1.ok, true); assert.deepEqual(calls[0], ['bookmark', 'host paragraph', 'text', 'MyBookmark', true]); assert.deepEqual(log, []);
  const r2 = exec(op({ type: 'pageNumber', link: false }), [mkPara('target words here', calls), mkPara('host paragraph', calls)], ['MyBookmark'], log);
  assert.equal(r2.ok, true); assert.equal(r2.refreshed, true); assert.equal(r2.selectionCleared, true); assert.deepEqual(calls[1], ['bookmark', 'host paragraph', 'pageNum', 'MyBookmark', false]);
  // the refresh is SCOPED: ONLY the new field's cached text ('0', after the 14-char label) is selected, the by-selection refresh runs, the selection is cleared
  assert.deepEqual(calls.slice(2, 4), [['range', 14, 15], ['select']]); assert.deepEqual(log, ['refresh:true', 'deselect']);
  const logN = log.length; const paras3 = [mkPara('target words here', calls), mkPara('host paragraph', calls)];
  exec(op({ type: 'aboveBelow' }), paras3, ['MyBookmark'], log);
  assert.deepEqual(calls[calls.length - 1], ['bookmark', 'host paragraph', 'aboveBelow', 'MyBookmark', true]); assert.equal(log.length, logN);
});

test('engine: a heading target passes the heading PARAGRAPH object (found by its exact text), never the text or an index', () => {
  const calls = []; const log = [];
  const head = Object.assign(mkPara('Chapter One', calls), { __text: 'Chapter One' });
  const paras = [head, mkPara('host paragraph', calls)];
  const r = exec(op({ target: { heading: { text: 'Chapter One' } }, type: 'pageNumber' }), paras, [], log);
  assert.equal(r.ok, true); assert.deepEqual(calls[0], ['heading', 'host paragraph', 'pageNum', 'Chapter One', true]); assert.deepEqual(log, ['refresh:true', 'deselect']);
});

test('engine RED: a missing / ambiguous host, a bookmark the document lacks, a missing / ambiguous heading, a call that answers false -> named, nothing refreshed', () => {
  const calls = []; const log = [];
  const host = () => mkPara('host paragraph', calls);
  assert.equal(exec(op(), [mkPara('other', calls)], ['MyBookmark'], log).reason, 'cross-reference-host-not-found');
  assert.equal(exec(op(), [host(), host()], ['MyBookmark'], log).reason, 'cross-reference-host-not-found');
  assert.equal(exec(op(), [host()], ['Other'], log).reason, 'cross-reference-bookmark-not-found');
  assert.equal(exec(op({ target: { heading: { text: 'Gone' } } }), [host()], [], log).reason, 'cross-reference-heading-not-found');
  assert.equal(exec(op({ target: { heading: { text: 'Chapter One' } } }), [host(), mkPara('Chapter One', calls), mkPara('Chapter One', calls)], [], log).reason, 'cross-reference-heading-not-found');
  const f = exec(op({ type: 'pageNumber' }), [mkPara('host paragraph', calls, { bm: false })], ['MyBookmark'], log);
  assert.equal(f.ok, false); assert.equal(f.reason, 'cross-reference-call-not-true'); assert.equal(f.returned, 'false');
  assert.deepEqual(log, []);
  const noMethod = exec(op(), [{ GetClassType: () => 'paragraph', GetText: () => 'host paragraph', GetElementsCount: () => 0, GetElement: () => null }], ['MyBookmark'], log);
  assert.equal(noMethod.reason, 'cross-reference-call-not-true');
  const boom = exec(op(), [Object.assign(host(), { AddBookmarkCrossRef: () => { throw new Error('boom'); } })], ['MyBookmark'], log);
  assert.equal(boom.reason, 'cross-reference-threw');
  const refreshBoom = vm.runInNewContext(`(function(){${fam.lower(op({ type: 'pageNumber' })).body}})()`, { Api: { GetDocument: () => ({ ...mkDoc([host()], ['MyBookmark'], []), UpdateAllFields: () => { throw new Error('r'); } }) } });
  assert.equal(refreshBoom.reason, 'cross-reference-refresh-threw');
  // the scoped refresh needs the field's range: a range that cannot be selected -> named, NEVER a silent fall back to the whole-document refresh
  const noSel = exec(op({ type: 'pageNumber' }), [mkPara('host paragraph', calls, { sel: false })], ['MyBookmark'], log);
  assert.equal(noSel.reason, 'cross-reference-refresh-range-unavailable'); assert.ok(!log.includes('refresh:false'));
  // a selection that cannot be cleared is REPORTED, the page number is still refreshed
  const noDeselect = vm.runInNewContext(`(function(){${fam.lower(op({ type: 'pageNumber' })).body}})()`, { Api: { GetDocument: () => ({ ...mkDoc([host()], ['MyBookmark'], []), RemoveSelection: () => { throw new Error('d'); } }) } });
  assert.equal(noDeselect.ok, true); assert.equal(noDeselect.selectionCleared, false);
});

// ---- verify ---------------------------------------------------------------------------------------

const afterWith = (b, hostText, extra = {}) => { const a = JSON.parse(JSON.stringify(b)); a.blocks.find(x => x.text === 'host paragraph').text = hostText; for (const [t, n] of Object.entries(extra)) a.blocks.find(x => x.text === t).text = n; return a; };

test('verify: the host gains EXACTLY the expected cached result and nothing else moves', () => {
  const b = base();
  const ok = (o, hostText, extra) => fam.verifyPrimitive(o, { primary: b }, { primary: afterWith(b, hostText, extra) });
  assert.equal(ok(op(), 'host paragraph target words').ok, true);
  assert.equal(ok(op({ type: 'pageNumber' }), 'host paragraph 3').ok, true);
  assert.equal(ok(op({ type: 'aboveBelow' }), 'host paragraph above').ok, true);
  assert.equal(ok(op({ type: 'aboveBelow' }), 'host paragraph below').ok, true);
  assert.equal(ok(op({ target: { heading: { text: 'Chapter One' } } }), 'host paragraph Chapter One').ok, true);
  assert.equal(ok(op(), 'host paragraphtarget words').ok, true);                                  // no separating space in the stored text is the same text
});

test('verify RED: the page number left at 0 (no refresh), a wrong text, nothing added, the host text changed, ANOTHER paragraph changed, a paragraph lost -> not ok', () => {
  const b = base();
  const bad = (o, hostText, extra) => fam.verifyPrimitive(o, { primary: b }, { primary: afterWith(b, hostText, extra) });
  assert.equal(bad(op({ type: 'pageNumber' }), 'host paragraph 0').ok, false);                    // the LIVE #400 finding: the cached result is 0 until the refresh
  assert.equal(bad(op(), 'host paragraph some other words').ok, false);
  assert.equal(bad(op(), 'host paragraph').ok, false);
  assert.equal(bad(op({ type: 'aboveBelow' }), 'host paragraph here').ok, false);
  assert.equal(bad(op(), 'changed host target words').ok, false);
  assert.equal(bad(op(), 'host paragraph target words', { another: 'another changed' }).ok, false);
  const lost = afterWith(b, 'host paragraph target words'); lost.blocks.pop();
  assert.equal(fam.verifyPrimitive(op(), { primary: b }, { primary: lost }).evidence.reason, 'insert_cross_reference-paragraph-count-changed');
});

test('verify: the page-number refresh is SCOPED to the new field -- another paragraph holding a field must NOT move, for ANY type', () => {
  const b = base(); b.blocks[4].inline = ['fldSimple'];                                            // 'another' holds a field
  const a = afterWith(b, 'host paragraph 2', { another: 'another 7' });
  assert.equal(fam.verifyPrimitive(op({ type: 'pageNumber' }), { primary: b }, { primary: a }).ok, false);   // the whole-document-refresh side effect (LIVE: WITNESS-PAGEREF 0 -> 1) is a leak now
  const a2 = afterWith(b, 'host paragraph 2');
  assert.equal(fam.verifyPrimitive(op({ type: 'pageNumber' }), { primary: b }, { primary: a2 }).ok, true);  // the field paragraph unchanged -> ok
  const a3 = afterWith(b, 'host paragraph target words', { another: 'another 7' });
  assert.equal(fam.verifyPrimitive(op(), { primary: b }, { primary: a3 }).ok, false);
});

test('verify: a bookmark whose text is unreadable (null) only needs SOME cached text; wholeTaskChecks names the host', () => {
  const b = doc(base().blocks, [{ name: 'MyBookmark', text: null }]);
  assert.equal(fam.verifyPrimitive(op(), { primary: b }, { primary: afterWith(b, 'host paragraph whatever') }).ok, true);
  assert.equal(fam.verifyPrimitive(op(), { primary: b }, { primary: afterWith(b, 'host paragraph') }).ok, false);
  assert.equal(fam.wholeTaskChecks(op(), { primary: afterWith(base(), 'host paragraph 2') }).every(c => c.ok), true);
  assert.equal(fam.wholeTaskChecks(op({ selector: { text: 'gone' } }), { primary: base() }).every(c => c.ok), false);
  assert.equal(fam.producedText(op()), null);
  assert.equal(fam.addedText('a  b', 'a b c'), 'c');
});
