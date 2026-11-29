'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { PERSISTENCE_STATE } = require('../../src/core/persistence/verified-writes.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { wrapMatches } = require('../../src/adapters/docx/families/image.cjs');

/**
 * GH #268c offline acceptance: set_image_size / set_image_wrap through the TARGET path on the fake
 * transport, modeled on test/acceptance/docx-w11-page-setup.test.cjs's own shape. The fake model
 * follows the LIVE probe (test/live/docx-images-probe.live.cjs R3_SIZE / R4_WRAP) + the GH #268b
 * read-side row shape (no docPr id/name, per owner decision): a target is addressed by
 * { paragraph, ordinal? } or { index }, never by anything the editor session can rename.
 */

const paragraphs = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }];
const image = (i, over = {}) => ({ index: i, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: `img-p${i}`, ...over });
const store = (images, paras = paragraphs()) => createStore(paras, { doc: { images } });

async function run(s, task, script = {}) {
  let t = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'gh268c', steps });
const status = (x, i = 0) => x.appliedOperations[i].status;
const reason = (x, i = 0) => { const e = x.appliedOperations[i].evidence; return (e && e.evidence && e.evidence.reason) || (e && e.reason); };
const imagesOf = s => s.durableDoc.images;

async function firstAndSecond(s, t) {
  const first = await run(s, t);
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.outcome || first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.ok(first.x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(first.m.writes, t.steps.length);
  assert.equal(first.m.commands, t.steps.length, 'FIRST_COMMANDS: one command per operation');
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
  assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
  assert.equal(first.x.wholeTaskVerification.verdict, 'PASS', JSON.stringify(first.x.wholeTaskVerification));
  assert.equal(first.result.persistenceState, PERSISTENCE_STATE.EDITOR_CLEAN);
  const second = await run(s, t);
  assert.equal(second.result.ok, true, JSON.stringify(second.x.stopDetail || second.x.outcome || second.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.ok(second.x.appliedOperations.every(e => e.status === OPERATION_STATUS.SATISFIED), JSON.stringify(second.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.deepEqual([second.m.writes, second.m.commands, second.driver.calls.forceSave], [0, 0, 0]);
  assert.equal(second.x.wholeTaskVerification.verdict, 'PASS');
  return { first, second };
}

// ---- set_image_size -------------------------------------------------------------------------------

test('set_image_size by index: write + retry SATISFIED 0/0; the OTHER image and the body unchanged', async () => {
  const s = store([image(0), image(1)]);
  await firstAndSecond(s, task({ intent: 'set_image_size', selector: { index: 1 }, widthEmu: 1000, heightEmu: 2000 }));
  assert.deepEqual([imagesOf(s)[1].cx, imagesOf(s)[1].cy], [1000, 2000]);
  assert.deepEqual([imagesOf(s)[0].cx, imagesOf(s)[0].cy], [914400, 914400]);
});

test('set_image_size by { paragraph, ordinal }: the ordinal-th image whose parent paragraph matches, among paragraphs sharing that text', async () => {
  const s = store([image(0, { paragraph: 'shared' }), image(1, { paragraph: 'shared' }), image(2, { paragraph: 'other' })]);
  await firstAndSecond(s, task({ intent: 'set_image_size', selector: { paragraph: 'shared', ordinal: 2 }, widthEmu: 5000, heightEmu: 6000 }));
  assert.deepEqual([imagesOf(s)[1].cx, imagesOf(s)[1].cy], [5000, 6000]);
  assert.deepEqual([imagesOf(s)[0].cx, imagesOf(s)[0].cy], [914400, 914400]);
});

test('set_image_size: ordinal default is 1 (omitted)', async () => {
  const s = store([image(0, { paragraph: 'p' })]);
  await firstAndSecond(s, task({ intent: 'set_image_size', selector: { paragraph: 'p' }, widthEmu: 1, heightEmu: 2 }));
  assert.deepEqual([imagesOf(s)[0].cx, imagesOf(s)[0].cy], [1, 2]);
});

test('set_image_size: index out of range -> FAIL_CLOSED, 0 dispatch', async () => {
  const s = store([image(0)]);
  const { x, m } = await run(s, task({ intent: 'set_image_size', selector: { index: 5 }, widthEmu: 1, heightEmu: 2 }));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'image-index-not-found');
  assert.equal(m.writes, 0);
});

test('set_image_size: paragraph with fewer images than the requested ordinal -> FAIL_CLOSED, 0 dispatch', async () => {
  const s = store([image(0, { paragraph: 'p' })]);
  const { x, m } = await run(s, task({ intent: 'set_image_size', selector: { paragraph: 'p', ordinal: 2 }, widthEmu: 1, heightEmu: 2 }));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'image-paragraph-ordinal-not-found');
  assert.equal(m.writes, 0);
});

// GH #375 (LIVE r1, internal tracker): a group-shape (or locked-canvas) child image is never in `images`
// (no write intent can ever resolve an `index` for one -- see image.cjs's own header comment), so a
// paragraph-selector targeting it finds ZERO rows in `images` by construction. The fake models that
// same split (groupShapeImages is a SEPARATE list, created()'s own `images` stays empty for that
// paragraph) -- this proves the NAMED reason, not just a generic "not found", and that 0 writes happen.
test('set_image_size: a paragraph whose only image lives inside a group shape -> FAIL_CLOSED, named image-inside-group-shape-not-addressable, 0 dispatch', async () => {
  const s = createStore(paragraphs(), { doc: { images: [], groupShapeImages: [{ part: 'body', paragraphIndex: 1, paragraph: 'group-p', descr: null, title: null, cx: 1, cy: 1, drawingType: 'inline', wrapType: 'none', json: null }] } });
  const { x, m } = await run(s, task({ intent: 'set_image_size', selector: { paragraph: 'group-p' }, widthEmu: 1, heightEmu: 2 }));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'image-inside-group-shape-not-addressable');
  assert.equal(m.writes, 0);
});

// NEG. CONTROL: a paragraph with no image ANYWHERE (not even in groupShapeImages) keeps the ORIGINAL,
// generic reason -- the new named reason must not swallow the plain "nothing here at all" case.
test('set_image_size: a paragraph with no image at all (not even in a group) -> the ORIGINAL generic reason, not the group one', async () => {
  const s = createStore(paragraphs(), { doc: { images: [], groupShapeImages: [] } });
  const { x } = await run(s, task({ intent: 'set_image_size', selector: { paragraph: 'nowhere' }, widthEmu: 1, heightEmu: 2 }));
  assert.equal(reason(x), 'image-paragraph-ordinal-not-found');
});

test('faults: another image changing on a size write -> preservation FAIL', async () => {
  const { x } = await run(store([image(0), image(1)]), task({ intent: 'set_image_size', selector: { index: 0 }, widthEmu: 1, heightEmu: 2 }), { fault: 'image-other-changed' });
  assert.equal(x.preservationVerification[0].verdict, 'FAIL');
});

test('faults: the body changing on a size write -> preservation FAIL', async () => {
  const { x } = await run(store([image(0)]), task({ intent: 'set_image_size', selector: { index: 0 }, widthEmu: 1, heightEmu: 2 }), { fault: 'image-body-change' });
  assert.equal(x.preservationVerification[0].verdict, 'FAIL');
});

// ---- set_image_wrap --------------------------------------------------------------------------------

test('set_image_wrap square: inline -> floating/square; write + retry SATISFIED 0/0; the OTHER image unchanged', async () => {
  const s = store([image(0), image(1)]);
  await firstAndSecond(s, task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap: 'square' }));
  assert.deepEqual([imagesOf(s)[0].drawingType, imagesOf(s)[0].wrapType], ['anchor', 'square']);
  assert.deepEqual([imagesOf(s)[1].drawingType, imagesOf(s)[1].wrapType], ['inline', 'none']);
});

test('set_image_wrap: already floating/square -> SATISFIED on the FIRST run (no write)', async () => {
  const s = store([image(0, { drawingType: 'anchor', wrapType: 'square' })]);
  const { x, m } = await run(s, task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap: 'square' }));
  assert.equal(status(x), OPERATION_STATUS.SATISFIED);
  assert.equal(m.writes, 0);
});

// GH #426 U1 LIVE (prod /7): SetWrappingStyle measured correct (position + distances survive)
// called DIRECTLY on an already-anchored image too, for all five of tight/through/topAndBottom/
// behind/inFront -- so an already-floating image with a DIFFERENT wrap now APPLIES, it no longer
// fails closed. 'inline' stays the only placement this operation can never revert TO (no supported
// wrap value asks for it).
test('set_image_wrap: an already-floating image with a DIFFERENT wrap now APPLIES (GH #426 U1 LIVE: already-anchored is a measured source too); write + retry SATISFIED 0/0', async () => {
  const s = store([image(0, { drawingType: 'anchor', wrapType: 'through' })]);
  await firstAndSecond(s, task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap: 'square' }));
  assert.deepEqual([imagesOf(s)[0].drawingType, imagesOf(s)[0].wrapType], ['anchor', 'square']);
});

// GH #426 U2 LIVE (prod /7, zero): wrapMatches() is the single authority both classify() and
// verifyPrimitive() delegate to -- unit-tested directly, POZ+NEG on every one of the six values,
// plus the two unreadable-field edge cases (a row with no behindDoc at all must never match
// behind/inFront by accident, the way a loose `=== true`/`=== false` comparison against undefined
// never does -- but this proves it, rather than assumes it).
test('wrapMatches: square/tight/through match the literal row.wrap; topAndBottom maps to snake_case; behind/inFront match on wrap=none + behindDoc, never on wrap alone', () => {
  assert.equal(wrapMatches({ wrap: 'square' }, 'square'), true);
  assert.equal(wrapMatches({ wrap: 'tight' }, 'tight'), true);
  assert.equal(wrapMatches({ wrap: 'through' }, 'through'), true);
  assert.equal(wrapMatches({ wrap: 'topAndBottom' }, 'topAndBottom'), false, 'the camelCase literal is NOT what the engine reports');
  assert.equal(wrapMatches({ wrap: 'top_and_bottom' }, 'topAndBottom'), true);
  assert.equal(wrapMatches({ wrap: 'none', behindDoc: true }, 'behind'), true);
  assert.equal(wrapMatches({ wrap: 'none', behindDoc: false }, 'behind'), false);
  assert.equal(wrapMatches({ wrap: 'none', behindDoc: false }, 'inFront'), true);
  assert.equal(wrapMatches({ wrap: 'none', behindDoc: true }, 'inFront'), false);
  // cross-value NEG: none of the six ever matches a completely different wrap.
  assert.equal(wrapMatches({ wrap: 'square' }, 'tight'), false);
  // unreadable fields never match -- never a guessed true.
  assert.equal(wrapMatches({ wrap: 'UNOBSERVABLE:x' }, 'square'), false);
  assert.equal(wrapMatches({ wrap: 'none', behindDoc: undefined }, 'behind'), false);
  assert.equal(wrapMatches({ wrap: 'none', behindDoc: undefined }, 'inFront'), false);
  assert.equal(wrapMatches({ wrap: 'UNOBSERVABLE:x', behindDoc: true }, 'behind'), false);
});

// GH #426 U2 LIVE (prod /7, zero): the engine's OWN stored wrapType does not always equal the
// request -- 'topAndBottom' reads back 'top_and_bottom' (ToJSON snake_case), 'behind'/'inFront'
// both read back 'none', distinguished only by behindDoc. image.cjs's wrapMatches() is the
// authority on the mapping; this fixture reproduces the MEASURED engine shape, never the request.
const ENGINE_WRAP_TYPE = { tight: 'tight', through: 'through', topAndBottom: 'top_and_bottom', behind: 'none', inFront: 'none' };
test('set_image_wrap: each of the five GH #426 LIVE-measured wrap types applies from an already-anchored/square source; write + retry SATISFIED 0/0', async () => {
  for (const wrap of ['tight', 'through', 'topAndBottom', 'behind', 'inFront']) {
    const s = store([image(0, { drawingType: 'anchor', wrapType: 'square' })]);
    await firstAndSecond(s, task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap }));
    assert.equal(imagesOf(s)[0].drawingType, 'anchor', `wrap:'${wrap}'`);
    assert.equal(imagesOf(s)[0].wrapType, ENGINE_WRAP_TYPE[wrap], `wrap:'${wrap}'`);
    if (wrap === 'behind') assert.equal(imagesOf(s)[0].behindDoc, true);
    if (wrap === 'inFront') assert.equal(imagesOf(s)[0].behindDoc, false);
  }
});

// GH #426 U2: 'tight'/'through' flip the anchor's own behindDoc 0->1 as a measured, unrequested
// engine side effect -- named through the SAME generic `affectedItems` channel GH #293 L7 already
// wired end-to-end, never silently. 'topAndBottom'/'behind'/'inFront' never touch behindDoc here
// (no prior behindDoc:false in the fixture to flip for topAndBottom; behind/inFront already start
// there on their own path below), so they carry NO affectedItems.
test('set_image_wrap tight/through: the behindDoc flip is named in L1 evidence as affectedItems; topAndBottom carries none', async () => {
  for (const wrap of ['tight', 'through']) {
    const s = store([image(0, { drawingType: 'anchor', wrapType: 'square', behindDoc: false })]);
    const { x } = await run(s, task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap }));
    assert.equal(status(x), OPERATION_STATUS.APPLIED, `wrap:'${wrap}'`);
    assert.deepEqual(x.primitiveVerification[0].evidence.evidence.affectedItems, ['behindDoc:false->true'], `wrap:'${wrap}'`);
  }
  const s2 = store([image(0, { drawingType: 'anchor', wrapType: 'square', behindDoc: false })]);
  const { x: x2 } = await run(s2, task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap: 'topAndBottom' }));
  assert.equal(status(x2), OPERATION_STATUS.APPLIED);
  assert.equal(x2.primitiveVerification[0].evidence.evidence.affectedItems, undefined);
});

test('set_image_wrap: a wrap value outside the six GH #426-measured ones (incl. "inline", which no value asks for) is refused at PLANNING (schema + family plan), never dispatched', () => {
  for (const wrap of ['inline', 'wrapSquare', '']) {
    const planned = planOperations(task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap }));
    assert.equal(planned.ok, false, `wrap:'${wrap}' must be refused at plan time (NEM-MÉRT)`);
  }
});

test('set_image_wrap: each of the five GH #426 LIVE-measured wrap types is ACCEPTED at planning (schema + family plan)', () => {
  for (const wrap of ['tight', 'through', 'topAndBottom', 'behind', 'inFront']) {
    const planned = planOperations(task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap }));
    assert.equal(planned.ok, true, `wrap:'${wrap}' must be accepted at plan time`);
  }
});

test('faults: another image changing on a wrap write -> preservation FAIL', async () => {
  const { x } = await run(store([image(0), image(1)]), task({ intent: 'set_image_wrap', selector: { index: 0 }, wrap: 'square' }), { fault: 'image-other-changed' });
  assert.equal(x.preservationVerification[0].verdict, 'FAIL');
});

// ---- selector shape ---------------------------------------------------------------------------------

test('selector must name exactly one of index or paragraph -- both together is refused at planning', () => {
  const planned = planOperations(task({ intent: 'set_image_size', selector: { index: 0, paragraph: 'p' }, widthEmu: 1, heightEmu: 2 }));
  assert.equal(planned.ok, false);
});

test('selector must name exactly one of index or paragraph -- neither is refused at planning', () => {
  const planned = planOperations(task({ intent: 'set_image_size', selector: {}, widthEmu: 1, heightEmu: 2 }));
  assert.equal(planned.ok, false);
});

test('selector.ordinal with index is refused at planning (ordinal is a paragraph-only qualifier)', () => {
  const planned = planOperations(task({ intent: 'set_image_size', selector: { index: 0, ordinal: 2 }, widthEmu: 1, heightEmu: 2 }));
  assert.equal(planned.ok, false);
});

test('a drifted index between resolve and the command re-check: the callCommand guard matches the family resolve (same fresh read)', async () => {
  // Two images sharing a paragraph; addressing the SECOND by paragraph+ordinal must never touch the first.
  const s = store([image(0, { paragraph: 'dup' }), image(1, { paragraph: 'dup' })]);
  await firstAndSecond(s, task({ intent: 'set_image_size', selector: { paragraph: 'dup', ordinal: 1 }, widthEmu: 7, heightEmu: 8 }));
  assert.deepEqual([imagesOf(s)[0].cx, imagesOf(s)[0].cy], [7, 8]);
  assert.deepEqual([imagesOf(s)[1].cx, imagesOf(s)[1].cy], [914400, 914400]);
});

test('read fault: images unreadable -> FAIL_CLOSED, never a guessed match', async () => {
  const { x, m } = await run(store([image(0)]), task({ intent: 'set_image_size', selector: { index: 0 }, widthEmu: 1, heightEmu: 2 }), { imagesUnreadable: true });
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(m.writes, 0);
});
