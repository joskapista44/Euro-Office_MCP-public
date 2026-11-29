'use strict';

/**
 * GH #479 U10.2 (parent #467, track mode OFF only): set_core_properties, set_page_setup and
 * define_style no longer sit under the document-wide `document-has-pending-revisions` blanket
 * refusal. They address document / section-global state, not body text, and none of the three
 * families calls trackChangesRefusal from its own classify() -- so adapter.cjs's
 * adapterTrackChangesGate is the ONLY gate to open. The exemption covers
 * `document-has-pending-revisions` ONLY: a track-mode-ON document still refuses, named, and any
 * intent outside the list (add_bookmark) keeps the blanket refusal.
 * Paired with the L3 re-proof in docx-gh479-u10.2-doc-level-pending-revision-preservation.test.cjs.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { PENDING_REVISIONS_EXEMPT_DOC_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 4, textChanges: { TextAdd: [], TextRem: [{ author: 'A', text: 'x' }] } };
const TRACK_ON_TC = { trackModeOn: true, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };

const BODY = [{ kind: 'paragraph', text: 'GH479U10.2 body paragraph', locator: { fingerprint: 'x' } }];
const SECTION = { pageWidth: 12240, pageHeight: 15840, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }, columnsCount: 1, columnsSpaces: 0, startPageNumber: 1, type: 'nextPage' };

const STEPS = {
  set_core_properties: { intent: 'set_core_properties', title: 'GH479U10.2 title' },
  set_page_setup: { intent: 'set_page_setup', section: { index: 0, of: 1 }, size: { width: 11000, height: 14000 } },
  define_style: { intent: 'define_style', name: 'GH479U10.2 Style', text: { bold: true } },
  modify_style: { intent: 'modify_style', name: 'GH479U10.2 Existing', text: { size: 18 } },
};
const primaryWith = tc => ({
  blocks: BODY,
  document: { trackChanges: tc, protection: UNPROTECTED, core: { title: 'old', subject: '', keywords: '', creator: 'c' }, sections: [{ ...SECTION }], styles: { 'GH479U10.2 Existing': { text: { bold: true }, paragraph: {} } } },
});
const opOf = intent => {
  const planned = planOperations({ steps: [STEPS[intent]] });
  assert.equal(planned.ok, true, JSON.stringify(planned));
  return planned.operations[0];
};

test('the exemption list is exactly the four document-level intents, defined once', () => {
  assert.deepEqual([...PENDING_REVISIONS_EXEMPT_DOC_INTENTS].sort(), ['define_style', 'modify_style', 'set_core_properties', 'set_page_setup']);
});

for (const intent of Object.keys(STEPS)) {
  test(`classifyOperation: ${intent} on a PENDING-REVISIONS document (4 revisions, track mode off) reaches APPLY`, () => {
    const r = docxAdapter.classifyOperation(primaryWith(PENDING_TC), opOf(intent));
    assert.equal(r.state, 'APPLY', `expected APPLY, got ${r.state} (${JSON.stringify(r.evidence)})`);
  });

  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document STILL refuses document-track-changes-on-unsupported`, () => {
    const r = docxAdapter.classifyOperation(primaryWith(TRACK_ON_TC), opOf(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  });
}

test('POSITIVE CONTROL: a non-opened intent (rewrite_paragraph) on the SAME pending-revisions document still refuses document-has-pending-revisions', () => {
  const planned = planOperations({ steps: [{ intent: 'rewrite_paragraph', selector: { text: 'GH479U10.2 body paragraph' }, text: 'new' }] });
  assert.equal(planned.ok, true, JSON.stringify(planned));
  const r = docxAdapter.classifyOperation(primaryWith(PENDING_TC), planned.operations[0]);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// ---- product path (docx_execute_task handler on the fake transport) -----------------------------------------------------------
const FILE = '1303626';
const cfg = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
function product(script) {
  const store = createStore([{ text: 'Heading', level: 1, props: PLAIN }, { text: 'GH479U10.2 outside', props: PLAIN }], { doc: { styles: {}, sections: [{}] } });
  const createDriver = () => createFakeDocxDriver(store, { saveObserver: true, ...script });
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const tool = D.createDocxWriteTool({ configSource: cfg, gate: createSessionGate(), runtime, createDriver });
  return { store, tool };
}
const req = steps => ({ fileId: FILE, task: { steps } });

test('PRODUCT: define_style on a 4-pending-revision document is APPLIED -- the revision set is unchanged (L3 pass)', async () => {
  const p = product({ trackChanges: PENDING_TC });
  const r = await p.tool.handler(req([STEPS.define_style]));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 600));
  assert.doesNotMatch(JSON.stringify(r), /document-has-pending-revisions/);
  assert.equal(p.store.saves, 1, 'one durable write');
});

test('PRODUCT RED CONTROL: the SAME define_style on a TRACK-MODE-ON document writes nothing and names document-track-changes-on-unsupported', async () => {
  const p = product({ trackChanges: TRACK_ON_TC });
  const r = await p.tool.handler(req([STEPS.define_style]));
  assert.equal(p.store.saves, 0, 'nothing written');
  assert.match(JSON.stringify(r), /document-track-changes-on-unsupported/);
});
