'use strict';
// GH #479 U10 v6: an image's host block comes from its OWN top-level slot (paragraphIndex) when that is provable, so a pending change
// in a DIFFERENT block that merely carries the same (e.g. empty) text no longer refuses a clean image target.
const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { imageHostBlocks } = require('../../src/adapters/docx/families/image.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const TOP = [{ index: 0, id: 'idA', classType: 'paragraph' }, { index: 1, id: 'idB', classType: 'paragraph' }];
const imageRow = extra => ({ index: 0, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: 'host', part: 'body', ...extra });
const tcAt = el => ({ trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ type: 'TextAdd', author: 'A', date: 1000, reviewedElement: el, value: 'zzz', authorSeq: 0 }] });
const primaryFor = (tc, imgExtra, top = TOP) => normalizeInventory({
  html: '<p>host</p><p>host</p>',
  document: { images: [imageRow(imgExtra)], shapes: [], charts: [], trackChanges: tc, topLevelIds: top, protection: PROT },
  paragraphs: [{ text: 'host' }, { text: 'host' }],
});
const op = intent => { const p = planOperations({ steps: [{ intent, selector: { index: 0 }, ...(intent === 'replace_image' ? { source: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==' } : {}) }] }); assert.equal(p.ok, true); return p.operations[0]; };

for (const intent of ['delete_image', 'replace_image']) {
  test(`${intent}: a change in the OTHER 'host'-text block does not refuse the image's own block (own index proven)`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(tcAt('idA'), { paragraphIndex: 1 }), op(intent));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });
  test(`RED CONTROL: ${intent}: a change located IN the image's own block still refuses, named target-in-pending-change`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(tcAt('idB'), { paragraphIndex: 1 }), op(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'target-in-pending-change');
    assert.deepEqual(r.evidence.hostBlockIndexes, [1]);
  });
  test(`${intent}: with NO usable own index the wider text-match host set still applies (fail-closed, the old behaviour)`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(tcAt('idA'), {}), op(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'target-in-pending-change');
    assert.deepEqual(r.evidence.hostBlockIndexes, [0, 1]);
  });
}

test('imageHostBlocks: the own index is trusted only when count, class, block kind and text all line up', () => {
  const p = primaryFor(tcAt('idA'), { paragraphIndex: 1 });
  assert.deepEqual(imageHostBlocks(p, imageRow({ paragraphIndex: 1 })), { hosts: [1], how: 'own-index' });
  assert.equal(imageHostBlocks(p, imageRow({ paragraphIndex: 'UNOBSERVABLE:x' })).how, 'text-match');
  assert.equal(imageHostBlocks(p, imageRow({ paragraphIndex: 1, part: 'header:0:default' })).how, 'text-match');
  assert.equal(imageHostBlocks(p, imageRow({ paragraphIndex: 1, paragraph: 'other text' })).hosts.length, 0, 'text mismatch -> no pin, and no block carries that text');
  const short = primaryFor(tcAt('idA'), { paragraphIndex: 1 }, [TOP[0]]);
  assert.equal(imageHostBlocks(short, imageRow({ paragraphIndex: 1 })).how, 'text-match', 'a positional list of a different length cannot be trusted');
  const tbl = primaryFor(tcAt('idA'), { paragraphIndex: 1 }, [TOP[0], { index: 1, id: 'idB', classType: 'table' }]);
  assert.equal(imageHostBlocks(tbl, imageRow({ paragraphIndex: 1 })).how, 'text-match', 'a slot that is not a paragraph cannot host the pin');
  assert.deepEqual(imageHostBlocks(p, null), { hosts: [], how: 'no-paragraph-text' });
});
