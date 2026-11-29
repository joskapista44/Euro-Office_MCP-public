'use strict';

/**
 * GH #479 U10.5 (parent #467, track mode OFF only): delete_image, replace_image, delete_shape,
 * delete_chart, remove_section_break, remove_link and remove_bookmark no longer sit under the
 * document-wide `document-has-pending-revisions` blanket refusal. remove_bookmark has a SECOND copy
 * of the gate in the rich family's own classify() (add_bookmark / add_link stay closed). The L3
 * re-proof is in docx-gh479-u10.5-removal-pending-revision-preservation.test.cjs; whether a target
 * INSIDE a pending change also needs a pre-dispatch gate is decided by the LIVE probe's
 * 'tracked' rounds, not assumed here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const rich = require('../../src/adapters/docx/families/rich.cjs');
const { PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS, isExemptRemoval } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');

const MM = 36000;
const ANCHOR = 'GH479U10.5 anchor';
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 4, allChanges: rows(4) };
const TRACK_ON_TC = { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] };
const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const imageRow = { index: 0, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: 'host' };
const shapeRow = { index: 0, text: 't', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous: ANCHOR, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } } };
const chartRow = { index: 0, type: 'bar', cx: 90 * MM, cy: 60 * MM, paragraph: '', previous: ANCHOR, seriesJson: JSON.stringify([{ name: 'S', values: [1, 2] }]), categoriesJson: JSON.stringify(['A', 'B']), title: null, legend: null };

const CASES = {
  delete_image: { step: { intent: 'delete_image', selector: { index: 0 } }, html: '<p>host</p>', doc: { images: [imageRow] } },
  replace_image: { step: { intent: 'replace_image', selector: { index: 0 }, source: PNG }, html: '<p>host</p>', doc: { images: [imageRow] } },
  delete_shape: { step: { intent: 'delete_shape', selector: { afterParagraph: ANCHOR } }, html: `<p>${ANCHOR}</p><p>shape host</p>`, doc: { shapes: [shapeRow] } },
  delete_chart: { step: { intent: 'delete_chart', selector: { afterParagraph: ANCHOR } }, html: `<p>${ANCHOR}</p><p>chart host</p>`, doc: { charts: [chartRow] } },
  remove_section_break: { step: { intent: 'remove_section_break', section: { index: 0, of: 2 } }, html: '<p>s0</p><p>s1</p>', doc: { sections: [{ index: 0 }, { index: 1 }] }, extra: { paragraphs: [{ text: 's0', sectionIndex: 0 }, { text: 's1', sectionIndex: 1 }] } },
  remove_link: { step: { intent: 'remove_link', selector: { text: 'host link here' } }, html: '<p>host link here</p>', doc: {}, extra: { paragraphs: [{ text: 'host link here', hyperlinks: [{ text: 'link', url: 'x-link-target' }] }], runtime: { internalGate: { hyperlinkRemoveBridge: true } } } },
  remove_bookmark: { step: { intent: 'remove_bookmark', name: 'bm1' }, html: '<p>host</p>', doc: { bookmarks: [{ name: 'bm1', text: 'host' }] } },
};
// every pending revision is LOCATED -- in its own paragraph rev0..rev3 (engineInternalId == the revision's reviewedElement) --
// and none of those paragraphs is the host of any target below, so the dispatch-before target gate has nothing to refuse
const REVISED_HTML = rows(4).map((_, i) => `<p>revised paragraph ${i}</p>`).join('');
const REVISED_PARAGRAPHS = rows(4).map((_, i) => ({ text: `revised paragraph ${i}`, engineInternalId: `e${i}` }));
const primaryFor = (c, tc, over = {}) => normalizeInventory({
  html: c.html + REVISED_HTML,
  document: { shapes: [], charts: [], images: [], trackChanges: tc, protection: PROT, ...c.doc },
  ...(c.extra || {}),
  paragraphs: [...((c.extra && c.extra.paragraphs) || []), ...REVISED_PARAGRAPHS, ...(over.paragraphs || [])],
});
const opOf = c => { const p = planOperations({ steps: [c.step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('the removal exemption list is exactly the seven delete / replace / remove intents, disjoint from the earlier lists', () => {
  assert.deepEqual([...PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS].sort(), ['delete_chart', 'delete_image', 'delete_shape', 'remove_bookmark', 'remove_link', 'remove_section_break', 'replace_image']);
  const m = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
  for (const other of [m.PENDING_REVISIONS_EXEMPT_DOC_INTENTS, m.PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, m.PENDING_REVISIONS_EXEMPT_INSERT_INTENTS]) {
    assert.equal(PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS.filter(i => other.includes(i)).length, 0);
  }
});

for (const [intent, c] of Object.entries(CASES)) {
  test(`classifyOperation: ${intent} on a PENDING-REVISIONS document (4 revisions, track mode off) reaches APPLY with a real target`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(c, PENDING_TC), opOf(c));
    assert.equal(r.state, 'APPLY', `expected APPLY, got ${r.state} (${JSON.stringify(r.evidence)})`);
  });
  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document STILL refuses`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(c, TRACK_ON_TC), opOf(c));
    assert.equal(r.state, 'FAIL_CLOSED');
    // GH #479 U11.2c-B opened remove_link under track mode ON through the word /10 tracked Bridge capability: the adapter steps aside and the FAMILY decides -- on a runtime that does not carry it (this fixture has no
    // internalGate) it refuses with its own named reason. Every other removal intent keeps the blanket refusal.
    assert.equal(r.evidence.reason, intent === 'remove_link' ? 'docx-hyperlink-remove-tracked-bridge-runtime-not-proven' : 'document-track-changes-on-unsupported');
  });
}

test("remove_bookmark: the rich family's OWN classify() (bypassing the adapter) also reaches APPLY on a pending-revisions document, and still refuses track mode ON", () => {
  const c = CASES.remove_bookmark;
  assert.equal(rich.classify(primaryFor(c, PENDING_TC), opOf(c)).state, 'APPLY', 'the second, family-level copy of the gate must honor the exemption');
  const on = rich.classify(primaryFor(c, TRACK_ON_TC), opOf(c));
  assert.equal(on.state, 'FAIL_CLOSED');
  assert.equal(on.evidence.reason, 'document-track-changes-on-unsupported');
});

test('POSITIVE CONTROLS: rewrite_paragraph and format_text (still-closed, family-gated intents) keep the document-wide refusal on the same pending-revisions document', () => {
  for (const step of [{ intent: 'rewrite_paragraph', selector: { text: 'host' }, text: 'new' }, { intent: 'format_text', selector: { text: 'host' }, format: { bold: true } }]) {
    const p = planOperations({ steps: [step] });
    assert.equal(p.ok, true, `${step.intent} must actually plan`);
    assert.equal(isExemptRemoval(p.operations[0]), false, step.intent);
    const bare = normalizeInventory({ html: '<p>host</p>', document: { trackChanges: PENDING_TC, protection: PROT } });
    const adapter = docxAdapter.classifyOperation(bare, p.operations[0]);
    assert.equal(adapter.state, 'FAIL_CLOSED');
    assert.equal(adapter.evidence.reason, 'document-has-pending-revisions', `${step.intent} (adapter-level)`);
  }
});

// ---- the dispatch-BEFORE target gate (GH #479 U10.v3) ---------------------------------------------------------------------------
const { pendingRevisionTargetGate, PENDING_REVISIONS_TARGET_GATED_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const GATED = { delete_shape: CASES.delete_shape, delete_chart: CASES.delete_chart, delete_image: CASES.delete_image, replace_image: CASES.replace_image };
// where each gated target lives: the host paragraph that carries (or hosts) the revision
const HOST_TEXT = { delete_shape: 'shape host', delete_chart: 'chart host', delete_image: 'host', replace_image: 'host' };
const withHost = (intent, c) => c; // the hosts are already part of each case's html
const HOST_TC = { trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ type: 'TextAdd', author: 'ReviewerT', date: 1, reviewedElement: 'hostid', value: 'v', authorSeq: 0 }] };
const UNLOCATED_TC = { trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ type: 'TextAdd', author: 'ReviewerT', date: 1, reviewedElement: 'nowhere', value: 'v', authorSeq: 0 }] };

test('the gated intent list is the six object/boundary intents plus the nine table intents (U10.6) plus the four text-anchored intents (U10.9) plus the three part intents (U10.11) plus the six note intents (U10.10)', () => {
  assert.deepEqual([...PENDING_REVISIONS_TARGET_GATED_INTENTS].sort(), ['delete_chart', 'delete_image', 'delete_shape', 'format_table', 'remove_section_break', 'replace_image', ...require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs').PENDING_REVISIONS_EXEMPT_TABLE_INTENTS, ...require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs').PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS, ...require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs').PENDING_REVISIONS_EXEMPT_PART_INTENTS, ...require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs').PENDING_REVISIONS_EXEMPT_NOTE_INTENTS].sort());
});

for (const [intent, base] of Object.entries(GATED)) {
  const c = withHost(intent, base);
  test(`TARGET GATE: ${intent} whose host paragraph is ITSELF a pending change is refused BEFORE dispatch, named target-in-pending-change`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(c, HOST_TC, { paragraphs: [{ text: HOST_TEXT[intent], engineInternalId: 'hostid' }] }), opOf(c));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r.evidence));
    assert.equal(r.evidence.reason, 'target-in-pending-change');
  });
  test(`TARGET GATE: ${intent} on a document whose pending change cannot be LOCATED is refused, named pending-revision-location-unproven`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(c, UNLOCATED_TC), opOf(c));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r.evidence));
    assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
  });
  test(`TARGET GATE POSITIVE CONTROL: ${intent} with every pending change located ELSEWHERE still reaches APPLY`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(c, PENDING_TC), opOf(c));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });
}

test('TARGET GATE SCOPE: remove_link / remove_bookmark are NOT gated -- an unlocated pending change does not stop them (remove_section_break joined the gate in v5)', () => {
  for (const intent of ['remove_link', 'remove_bookmark']) {
    const r = docxAdapter.classifyOperation(primaryFor(CASES[intent], UNLOCATED_TC), opOf(CASES[intent]));
    assert.equal(r.state, 'APPLY', `${intent}: ${JSON.stringify(r.evidence)}`);
  }
});

test('TARGET GATE: a document with NO pending revision is never touched by the gate, and a non-gated op returns null', () => {
  const clean = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [] };
  assert.equal(pendingRevisionTargetGate(primaryFor(CASES.delete_shape, clean), opOf(CASES.delete_shape), [0]), null);
  assert.equal(pendingRevisionTargetGate(primaryFor(CASES.remove_link, UNLOCATED_TC), opOf(CASES.remove_link), []), null);
  assert.equal(pendingRevisionTargetGate(primaryFor(CASES.delete_shape, PENDING_TC), null, []), null);
});

test('TARGET GATE: an unreadable pending-revision list (count > 0, no rows) is refused, not waved through', () => {
  const noRows = { trackModeOn: false, pendingRevisionCount: 3, allChanges: [] };
  const r = pendingRevisionTargetGate(primaryFor(CASES.delete_image, noRows), opOf(CASES.delete_image), []);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
});

test('TARGET GATE: format_table has no paragraph host -- a located-elsewhere document passes the gate, an unlocated one is refused', () => {
  const op = { intent: 'format_table' };
  assert.equal(pendingRevisionTargetGate(primaryFor(CASES.delete_image, PENDING_TC), op, []), null);
  const r = pendingRevisionTargetGate(primaryFor(CASES.delete_image, UNLOCATED_TC), op, []);
  assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
});

test('TARGET GATE (fail-closed on an unreadable revision state): present-but-unreadable is refused; ABSENT is the never-requested convention; only a readable 0 lets the target through', () => {
  const op = opOf(CASES.delete_image);
  const withTc = tc => ({ ...primaryFor(CASES.delete_image, PENDING_TC), document: { ...primaryFor(CASES.delete_image, PENDING_TC).document, trackChanges: tc } });
  for (const [label, tc] of [['a named UNOBSERVABLE string', 'UNOBSERVABLE:trackChanges: boom'], ['null', null], ['an object without an integer count', { trackModeOn: false }], ['a negative count', { trackModeOn: false, pendingRevisionCount: -1 }], ['a non-integer count', { trackModeOn: false, pendingRevisionCount: '4' }]]) {
    const r = pendingRevisionTargetGate(withTc(tc), op, []);
    assert.ok(r && r.state === 'FAIL_CLOSED', `${label} must refuse`);
    assert.equal(r.evidence.reason, 'pending-revision-location-unproven', label);
  }
  assert.equal(pendingRevisionTargetGate(withTc({ trackModeOn: false, pendingRevisionCount: 0, allChanges: [] }), op, []), null, 'a readable count of 0 is the only way through');
  const absent = primaryFor(CASES.delete_image, PENDING_TC);
  const noTc = { ...absent, document: Object.fromEntries(Object.entries(absent.document).filter(([k]) => k !== 'trackChanges')) };
  assert.equal(pendingRevisionTargetGate(noTc, op, []), null, 'trackChanges never requested -> nothing to gate on (same convention as the adapter-level gate)');
});

test('TARGET GATE: a table-block host is honoured -- a pending change located in the table block itself is target-in-pending-change', () => {
  const op = { intent: 'format_table' };
  const primary = normalizeInventory({
    html: '<p>before</p><table><tr><td>c1</td></tr></table><p>after</p>',
    document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ type: 'TextAdd', author: 'ReviewerT', date: 1, reviewedElement: 'before-id', value: 'v', authorSeq: 0 }] }, protection: PROT },
    paragraphs: [{ text: 'before', engineInternalId: 'before-id' }],
  });
  assert.equal(primary.blocks[1].kind, 'table', 'fixture sanity: block 1 is the table');
  assert.equal(pendingRevisionTargetGate(primary, op, [0]).evidence.reason, 'target-in-pending-change', 'the change is located in block 0 -- a host');
  assert.equal(pendingRevisionTargetGate(primary, op, [1]), null, 'located in block 0 only; the table block (1) is the host -- no objection');
});
