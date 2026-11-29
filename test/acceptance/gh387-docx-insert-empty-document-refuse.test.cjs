'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

/**
 * GH #387 (DOCX PU, first of the owner's complaint, the root): LIVE run 73f630 (main a987664f,
 * test/live/docx-simple-agent-tasks-product.live.cjs T1 naiveFill) measured that a brand-new
 * document's SOLE first paragraph is NOT "" but " " (one space -- the product's own read_text
 * convention for the GH #307 empty-document shape, see gh228-docx-write-release.test.cjs). An
 * insert_paragraph_after/before anchored on that paragraph by { text: " " } resolves (norm()
 * matches it) and classifies APPLY, but the editor command (families/paragraph.cjs insertBody,
 * EXACT_PARAGRAPH_LOOKUP) never finds the anchor LIVE -- the live-view text this JS side resolved
 * the anchor from carries the paragraph's own trailing end-of-paragraph artifact, while the
 * in-editor lookup strips exactly that artifact off its own GetText() before comparing. The two
 * sides disagree, `exactParagraphOf` returns null, and the command's own `if (!anchor) return;`
 * makes the whole write a silent no-op: DISPATCHED_OUTCOME_UNKNOWN, nothing landed.
 *
 * Fix (families/paragraph.cjs classifyInsert): refused pre-dispatch, NAMED, the moment the anchor
 * resolves to the document's sole, normalized-empty paragraph -- never left to dispatch into that
 * uncertainty. The pointed-to, measured-working alternative is rewrite_paragraph + emptyDocument
 * (GH #307), which never searches for an anchor by text.
 *
 * Offline only (the fake driver is meta-based, GH #233's own header comment -- it cannot replay
 * the LIVE text-search mismatch itself); this test proves the pre-dispatch guard this fix adds.
 * LIVE is a maintainer's (test/live/docx-simple-agent-tasks-product.live.cjs T1).
 */

const FILE = '1303626';
const NEW = 'GH387 FIRST PARAGRAPH';
const EMPTY_DOC_TEXT = ' '; // the measured GH #307 shape, not '' (SEL_TEXT minLength: 1 would refuse '' anyway)
const req = steps => ({ fileId: FILE, task: { steps } });
const texts = store => store.durable.map(x => x.text);

function product(paragraphs, script = {}) {
  const store = createStore(paragraphs);
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true, ...script }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });
  return { store, tool, writes: () => store.saves, opens: () => drivers.reduce((n, d) => n + d.calls.open, 0) };
}

for (const side of ['after', 'before']) {
  test(`GH #387: insert_paragraph_${side} anchored on the document's sole empty paragraph is REFUSED by name, pre-dispatch, zero writes -- never left to dispatch as an uncertain no-op`, async () => {
    const p = product([{ text: EMPTY_DOC_TEXT }]);
    const r = await p.tool.handler(req([{ intent: `insert_paragraph_${side}`, selector: { text: EMPTY_DOC_TEXT }, text: NEW }]));
    assert.equal(r.ok, false, JSON.stringify(r));
    assert.equal((r.operations || []).some(o => o.status === 'APPLIED'), false);
    const reasons = (r.operations || []).map(o => o.failure && o.failure.reason);
    assert.ok(reasons.some(x => x === 'insert-anchor-empty-document-use-rewrite-paragraph-empty-document'), JSON.stringify(r));
    assert.equal(p.writes(), 0);
    assert.deepEqual(texts(p.store), [EMPTY_DOC_TEXT], 'the document is unchanged');
  });
}

test('GH #387: the SAME guard fires when the live-measured shape is a genuinely empty string too (defence in depth, not just the " " artifact)', async () => {
  const p = product([{ text: '' }]);
  const r = await p.tool.handler(req([{ intent: 'insert_paragraph_after', selector: { text: ' ' }, text: NEW }]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(p.writes(), 0);
});

test('GH #387 NEGATIVE CONTROL: a sole paragraph that is NOT empty (ordinary single-paragraph document) is unaffected -- inserts normally, APPLIED', async () => {
  const p = product([{ text: 'Not empty' }]);
  const r = await p.tool.handler(req([{ intent: 'insert_paragraph_after', selector: { text: 'Not empty' }, text: NEW }]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.operations.map(o => o.status), ['APPLIED']);
  assert.deepEqual(texts(p.store), ['Not empty', NEW]);
});

test('GH #387 NEGATIVE CONTROL: an empty-looking paragraph that is NOT the document\'s sole block is unaffected by this guard (out of the measured GH #307 shape) -- inserts normally, APPLIED', async () => {
  const p = product([{ text: ' ' }, { text: 'Second paragraph' }]);
  const r = await p.tool.handler(req([{ intent: 'insert_paragraph_after', selector: { text: ' ' }, text: NEW }]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.operations.map(o => o.status), ['APPLIED']);
  assert.deepEqual(texts(p.store), [' ', NEW, 'Second paragraph']);
});
