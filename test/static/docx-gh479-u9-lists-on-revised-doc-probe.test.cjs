'use strict';

/**
 * GH #479 U9.1 (v2 fix #ref): offline-only checks on
 * test/live/docx-gh479-u9-lists-on-revised-doc-probe.live.cjs -- the harness itself needs a real
 * DS session and is NOT run here. Coverage: the module loads cleanly (node --check equivalent),
 * the pure comparator/helper functions (`sameChanges`/`changeIdentity`/`typeLevelOf`/
 * `sameTypeLevel`/`othersUnchanged`/`othersUnchangedOk`/`pendingCountOf`/`rawRowOf`), the
 * embedded/composed raw Builder script strings (`seedListsBody()` + the imported `commandBody()`/
 * `b18BridgeWritePrelude()` composition, for ALL 6 list intents) parse as valid JS (vm.Script
 * syntax check -- they only ever run inside the DS Builder sandbox, never here), the harness's
 * OWN literals (the 6 target paragraph texts) do not collide with the h393 fixture it reuses
 * SETUP from, nor with each other -- the SAME no-collision discipline the U8.1 static test
 * already uses -- AND, per a maintainer's v2 KÉRÉS 3, one case that drives `typeLevelOf()`
 * against the REAL, product-generated `read_numbering`/`read_text` output shape (the
 * `createReadTool`+`createFakeDocxDriver` acceptance fixture `docx-gh225-docx-numbering-read.
 * test.cjs` already uses), so a FUTURE shape drift between `read_numbering`'s real projection and
 * this harness's own adapter fails HERE, not after another LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createReadTool } = require('../../src/server/read-tools.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { fakeBroker, FILE } = require('../fakes/read-editors.cjs');

const HARNESS = '../live/docx-gh479-u9-lists-on-revised-doc-probe.live.cjs';
const H393 = '../live/docx-gh393-track-changes-read-product.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh479-u9-lists-on-revised-doc-probe.live.cjs',
  'test/live/docx-gh393-track-changes-read-product.live.cjs',
);

test('the harness module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('the harness exports the full set of pure helpers + fixture literals it promises (no silent rename)', { skip }, () => {
  const h = require(HARNESS);
  for (const k of ['main', 'seedListsBody', 'buildCopy', 'buildPlainCopy', 'runListMatrix', 'runNegControl',
    'sameChanges', 'changeIdentity', 'pendingCountOf', 'typeLevelOf', 'sameTypeLevel', 'othersUnchanged', 'othersUnchangedOk', 'rawRowOf',
    'NEG_STEPS', 'NEG_EXPECTED_REASON', 'NEG_SELECTOR',
    'P_PLAIN', 'P_LEVEL', 'P_INDENT', 'P_OUTDENT', 'P_TYPE', 'P_REMOVE', 'ALL_TARGETS']) {
    assert.ok(Object.prototype.hasOwnProperty.call(h, k), `missing export: ${k}`);
  }
  assert.deepEqual(h.ALL_TARGETS, [h.P_PLAIN, h.P_LEVEL, h.P_INDENT, h.P_OUTDENT, h.P_TYPE, h.P_REMOVE]);
});

// ---- typeLevelOf / sameTypeLevel (v2: reads the dedicated, public read_numbering `items[]`
// array -- GH #225 shape, {text, kind, numbering:{present,type,numId,level,...}|null,
// numberingGap?} -- NEVER list.cjs's own listState(), which v1 WRONGLY called against read_text's
// public blocks; see docx-gh479-u9-lists-on-revised-doc-probe-shape.test.cjs below for a case
// against the REAL product-generated shape) --------------------------------------------------

test('typeLevelOf: a listed item -> {ok:true, type, level}, read straight off the read_numbering item', { skip }, () => {
  const h = require(HARNESS);
  const items = [{ text: 'B', kind: 'list_item', numbering: { present: true, type: 'bullet', numId: 'n1', level: 2, levelFormats: null, format: {} } }];
  assert.deepEqual(h.typeLevelOf(items, 'B'), { ok: true, type: 'bullet', level: 2 });
});

test('typeLevelOf: an ordinary (non-list) paragraph -> numbering:{present:false} -> {ok:true, type:"normal", level:null}', { skip }, () => {
  const h = require(HARNESS);
  const items = [{ text: 'A', kind: 'paragraph', numbering: { present: false } }];
  assert.deepEqual(h.typeLevelOf(items, 'A'), { ok: true, type: 'normal', level: null });
});

test('typeLevelOf: target not found / ambiguous / numbering unreadable (null, or a named gap) -> {ok:false, reason}, never a throw or a guessed state', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.typeLevelOf([], 'nope').ok, false);
  assert.equal(h.typeLevelOf([{ text: 'A', kind: 'paragraph', numbering: null, numberingGap: 'unread' }], 'A').reason, 'unread');
  assert.equal(h.typeLevelOf([{ text: 'A', kind: 'paragraph', numbering: null }], 'A').reason, 'numbering-unreadable', 'no named gap -- a generic fallback reason, never assumed normal');
  const dup = [{ text: 'X', kind: 'paragraph', numbering: { present: false } }, { text: 'X', kind: 'paragraph', numbering: { present: false } }];
  assert.equal(h.typeLevelOf(dup, 'X').ok, false);
  assert.equal(h.typeLevelOf([{ text: 'A', kind: 'list_item', numbering: { present: true, type: 'UNOBSERVABLE:list-block-missing', level: 0 } }], 'A').reason, 'numbering-type-unobservable', 'an UNOBSERVABLE type is a named refusal, never silently treated as a real type string');
});

test('sameTypeLevel: true only when both sides are ok AND type+level match exactly', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.sameTypeLevel({ ok: true, type: 'bullet', level: 0 }, { ok: true, type: 'bullet', level: 0 }), true);
  assert.equal(h.sameTypeLevel({ ok: true, type: 'bullet', level: 0 }, { ok: true, type: 'bullet', level: 1 }), false);
  assert.equal(h.sameTypeLevel({ ok: true, type: 'bullet', level: 0 }, { ok: true, type: 'numbered', level: 0 }), false);
  assert.equal(h.sameTypeLevel({ ok: false }, { ok: true, type: 'bullet', level: 0 }), false);
});

// ---- othersUnchanged / othersUnchangedOk --------------------------------------------------------

const plainItems = texts => texts.map(t => ({ text: t, kind: 'paragraph', numbering: { present: false } }));

test('othersUnchanged: checks every ALL_TARGETS entry EXCEPT the one being mutated; a changed OTHER target is caught', { skip }, () => {
  const h = require(HARNESS);
  const before = plainItems(h.ALL_TARGETS);
  const after = h.ALL_TARGETS.map(t => (t === h.P_LEVEL ? { text: t, kind: 'list_item', numbering: { present: true, type: 'bullet', level: 1 } } : { text: t, kind: 'paragraph', numbering: { present: false } }));
  const diff = h.othersUnchanged(before, after, h.P_PLAIN);
  assert.ok(!Object.prototype.hasOwnProperty.call(diff, h.P_PLAIN), 'the excepted target itself is never checked');
  assert.equal(diff[h.P_LEVEL].unchanged, false, 'P_LEVEL silently became a list item -- caught as an unwanted side effect');
  assert.equal(h.othersUnchangedOk(diff), false);
});

test('othersUnchanged: identical before/after -> every OTHER target unchanged, othersUnchangedOk true', { skip }, () => {
  const h = require(HARNESS);
  const items = plainItems(h.ALL_TARGETS);
  const diff = h.othersUnchanged(items, items, h.P_REMOVE);
  assert.equal(Object.keys(diff).length, h.ALL_TARGETS.length - 1);
  assert.equal(h.othersUnchangedOk(diff), true);
});

// ---- rawRowOf (a maintainer's v2 KÉRÉS 2: a NEM-MERT carries BOTH raw rows for one-run diagnosis) -------

test('rawRowOf: finds the matching read_text block AND the matching read_numbering item by exact text, null when absent on either side', { skip }, () => {
  const h = require(HARNESS);
  const fresh = { text: { blocks: [{ kind: 'paragraph', text: 'A' }, { kind: 'paragraph', text: 'B' }] }, numbering: { items: [{ text: 'A', kind: 'paragraph', numbering: { present: false } }] } };
  assert.deepEqual(h.rawRowOf(fresh, 'A'), { read_text_block: { kind: 'paragraph', text: 'A' }, read_numbering_item: { text: 'A', kind: 'paragraph', numbering: { present: false } } });
  assert.deepEqual(h.rawRowOf(fresh, 'B'), { read_text_block: { kind: 'paragraph', text: 'B' }, read_numbering_item: null });
  assert.deepEqual(h.rawRowOf({ text: null, numbering: null }, 'A'), { read_text_block: null, read_numbering_item: null });
});

// ---- v2 KÉRÉS 3: drive typeLevelOf()/othersUnchanged() against the REAL, product-
// generated read_numbering/read_text shape (the SAME createReadTool+createFakeDocxDriver
// acceptance harness docx-gh225-docx-numbering-read.test.cjs already uses) -- this is the SHAPE
// a future drift would actually have to survive, not a hand-rolled approximation of it. -------

async function realNumberingItems(paragraphs, opts) {
  const s = createStore(paragraphs, opts);
  const b = fakeBroker('docx');
  const tool = createReadTool('docx', { configSource: b.source, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(s) });
  const r = await tool.handler({ fileId: FILE, operation: 'read_numbering' });
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result.items;
}

test('typeLevelOf against the REAL read_numbering product shape: a bullet list item, a numbered list item and a plain paragraph all resolve correctly -- this is exactly the v1 regression (listState() against read_text could not do this at all)', { skip }, async () => {
  const h = require(HARNESS);
  const paras = [
    { text: 'Bullet A', props: {}, list: { type: 'bullet', level: 0, numId: 'n1' } },
    { text: 'Numbered A', props: {}, list: { type: 'numbered', level: 1, numId: 'n2' } },
    { text: 'Plain paragraph', props: {} },
  ];
  const items = await realNumberingItems(paras);
  assert.deepEqual(h.typeLevelOf(items, 'Bullet A'), { ok: true, type: 'bullet', level: 0 });
  assert.deepEqual(h.typeLevelOf(items, 'Numbered A'), { ok: true, type: 'numbered', level: 1 });
  assert.deepEqual(h.typeLevelOf(items, 'Plain paragraph'), { ok: true, type: 'normal', level: null });
});

test('othersUnchanged against the REAL read_numbering product shape: all-plain before/after, one target excepted -> every other target unchanged', { skip }, async () => {
  const h = require(HARNESS);
  const paras = h.ALL_TARGETS.map(t => ({ text: t, props: {} }));
  const items = await realNumberingItems(paras);
  const diff = h.othersUnchanged(items, items, h.P_PLAIN);
  assert.equal(Object.keys(diff).length, h.ALL_TARGETS.length - 1);
  assert.equal(h.othersUnchangedOk(diff), true);
});

// ---- changeIdentity / sameChanges (SAME shape as the U8.1 harness, duplicated on purpose -- see
// the module doc: each live probe owns its own small comparator, no cross-harness import) --------

test('changeIdentity: only type/author/date/reviewedElement/value -- object/identifier dropped', { skip }, () => {
  const h = require(HARNESS);
  const row = { type: 'insert', author: 'ReviewerA', date: 'd1', reviewedElement: 'r1', value: 'x', object: { blockIndex: 1 }, identifier: 'sha:x' };
  assert.deepEqual(h.changeIdentity(row), { type: 'insert', author: 'ReviewerA', date: 'd1', reviewedElement: 'r1', value: 'x' });
});

test('sameChanges: identical identity lists -> ok:true even when object/identifier differ; a real difference -> ok:false; an unreadable side -> ok:false, named reason', { skip }, () => {
  const h = require(HARNESS);
  const before = { changes: [{ type: 'delete', author: 'A', date: 'd', reviewedElement: 'r', value: 'x', identifier: 'OLD' }] };
  const after = { changes: [{ type: 'delete', author: 'A', date: 'd', reviewedElement: 'r', value: 'x', identifier: 'NEW' }] };
  assert.equal(h.sameChanges(before, after).ok, true);
  assert.equal(h.sameChanges(before, { changes: [] }).ok, false);
  assert.deepEqual(h.sameChanges({ changes: null }, { changes: [] }), { ok: false, reason: 'changes-unreadable', before: null, after: [] });
});

// ---- pendingCountOf -------------------------------------------------------------------------------

test('pendingCountOf: reads result.text.trackChanges.pendingRevisionCount only when it is a real integer', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.pendingCountOf({ text: { trackChanges: { pendingRevisionCount: 4 } } }), 4);
  assert.equal(h.pendingCountOf({ text: { trackChanges: { pendingRevisionCount: 0 } } }), 0);
  assert.equal(h.pendingCountOf({ text: { trackChanges: null } }), null);
  assert.equal(h.pendingCountOf({ text: null }), null);
  assert.equal(h.pendingCountOf(null), null);
});

// ---- the harness's own literals never collide with the h393 fixture, nor with each other --------

test('the 6 own target literals do not collide with any h393 SETUP fixture literal', { skip }, () => {
  const h = require(HARNESS);
  const h393 = require(H393);
  const fixtureLiterals = [
    h393.OUTSIDE, h393.P_PLAIN_BASE, h393.P_INS_BASE, h393.P_INS_TRACKED_SUFFIX,
    h393.P_DEL_BASE, h393.P_DEL_WORD, h393.P_FMT_BASE, h393.P_WITNESS_BASE, h393.P_WITNESS_TRACKED_SUFFIX,
  ];
  for (const lit of h.ALL_TARGETS) for (const fixtureLit of fixtureLiterals) assert.notEqual(lit, fixtureLit, `${lit} collides with ${fixtureLit}`);
});

test('the 6 own target literals are pairwise distinct (each must be independently re-findable by exact text)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(new Set(h.ALL_TARGETS).size, h.ALL_TARGETS.length);
});

// ---- NEG CONTROL step shapes are schema-complete for list.cjs's own plan() ----------------------

test('NEG_STEPS carries exactly the 6 intents the kiosztás named, each schema-complete for list.cjs plan()', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(Object.keys(h.NEG_STEPS).sort(), ['apply_list', 'indent_list_item', 'outdent_list_item', 'remove_list', 'set_list_level', 'set_list_type']);
  for (const step of Object.values(h.NEG_STEPS)) {
    assert.ok(step.selector && typeof step.selector.text === 'string' && step.selector.text.trim() !== '', `${step.intent}: selector.text required`);
  }
  assert.equal(h.NEG_STEPS.apply_list.type, 'bullet');
  assert.ok(Number.isInteger(h.NEG_STEPS.apply_list.level));
  assert.ok(Number.isInteger(h.NEG_STEPS.set_list_level.level));
  assert.equal(h.NEG_STEPS.set_list_type.type, 'numbered');
});

test('NEG_STEPS all point at the SAME non-existent selector (the census: the blanket gate runs before target resolution, so this must not matter)', { skip }, () => {
  const h = require(HARNESS);
  for (const step of Object.values(h.NEG_STEPS)) assert.deepEqual(step.selector, h.NEG_SELECTOR);
});

test('NEG_EXPECTED_REASON names the two blanket refusals the U7 census measured for all 6 list intents (adapter.cjs:555): off -> document-has-pending-revisions, on -> document-track-changes-on-unsupported', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.NEG_EXPECTED_REASON, { off: 'document-has-pending-revisions', on: 'document-track-changes-on-unsupported' });
});

// ---- the embedded/composed Builder script strings parse as valid JS (vm.Script syntax check only) ----

test('seedListsBody() produces a syntactically valid script body', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.seedListsBody()}})`));
});

test('list.cjs commandBody(), called directly with the meta shapes this harness builds for all 6 intents, parses as valid JS', { skip }, () => {
  const { commandBody } = require('../../src/adapters/docx/families/list.cjs');
  const shapes = [
    { listAction: 'apply_list', targetText: 'x', type: 'bullet', level: 0, beforeType: 'normal', beforeLevel: null },
    { listAction: 'set_list_level', targetText: 'x', level: 2, beforeType: 'bullet', beforeLevel: 0 },
    { listAction: 'indent_list_item', targetText: 'x', beforeType: 'bullet', beforeLevel: 0 },
    { listAction: 'outdent_list_item', targetText: 'x', beforeType: 'bullet', beforeLevel: 1 },
    { listAction: 'set_list_type', targetText: 'x', type: 'numbered', beforeType: 'bullet', beforeLevel: 0 },
    { listAction: 'remove_list', targetText: 'x', beforeType: 'bullet', beforeLevel: 0, bridgeNumberingRemove: true },
  ];
  for (const meta of shapes) assert.doesNotThrow(() => new vm.Script(`(function(){${commandBody(meta)}})`), `meta=${JSON.stringify(meta)}`);
});

test('the composed b18BridgeWritePrelude() + commandBody(remove_list meta) shape (this harness\'s OWN way of invoking the numbering-removal primitive directly) parses as valid JS', { skip }, () => {
  const { b18BridgeWritePrelude } = require('../../src/drivers/eurooffice/docx-driver.cjs');
  const { commandBody } = require('../../src/adapters/docx/families/list.cjs');
  const meta = { listAction: 'remove_list', targetText: 'x', beforeType: 'bullet', beforeLevel: 0, bridgeNumberingRemove: true };
  assert.doesNotThrow(() => new vm.Script(`(function(){${b18BridgeWritePrelude()}${commandBody(meta)}})`));
});

// ---- v4 (item 3): the task-shape the PRODUCT round's own roundAnchored() relies on --
// a two-step task [set_list_level(anchor), <relative move>] clears the M5 anchor rule, a one-step
// relative move on its own does not. Through the REAL `planOperations` (adapter.cjs), the exact
// mechanism the product itself runs -- never re-derived from list.cjs's own annotateTask() alone.

test('v4: planOperations -- a single-step indent_list_item/outdent_list_item is relativeUnprovable (the named refusal roundAnchored()\'s CONTROL round expects)', () => {
  const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
  for (const intent of ['indent_list_item', 'outdent_list_item']) {
    const r = planOperations({ id: 't', steps: [{ intent, selector: { text: 'x' } }] });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.operations[0].relativeUnprovable, true, `${intent}: a lone relative step must be flagged unprovable`);
  }
});

test('v4: planOperations -- a PRECEDING set_list_level on the SAME target anchors the following indent_list_item/outdent_list_item (relativeUnprovable falsy)', () => {
  const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
  for (const intent of ['indent_list_item', 'outdent_list_item']) {
    const r = planOperations({
      id: 't',
      steps: [
        { intent: 'set_list_level', selector: { text: 'x' }, level: intent === 'outdent_list_item' ? 1 : 0 },
        { intent, selector: { text: 'x' } },
      ],
    });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.ok(!r.operations[1].relativeUnprovable, `${intent}: anchored by the preceding set_list_level, must not be flagged unprovable`);
  }
});

test('v4: runProductControl is still exported (the harness\'s own PRODUCT round entry point)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.runProductControl, 'function');
});
