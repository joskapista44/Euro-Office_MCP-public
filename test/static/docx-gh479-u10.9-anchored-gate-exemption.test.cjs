'use strict';
// GH #479 U10.9 (track mode OFF only): add_bookmark, add_link, set_numbering, set_content_control_value on a document with pending tracked changes --
// the exemption from `document-has-pending-revisions` (only), the dispatch-BEFORE target gate (host = the block(s) the target lives in) and the
// pending-revision L3 re-proof wrapped around each family's own verifyPreservation. Both gate copies (adapter + family) are driven.
const test = require('node:test');
const assert = require('node:assert/strict');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const rich = require('../../src/adapters/docx/families/rich.cjs');
const numbering = require('../../src/adapters/docx/families/numbering.cjs');
const ccv = require('../../src/adapters/docx/families/content-control-value.cjs');
const m = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const rev = el => ({ type: 'TextAdd', author: 'A', date: 1000, reviewedElement: el, value: 'zzz', authorSeq: 0 });
const tcOf = (...els) => ({ trackModeOn: false, pendingRevisionCount: els.length, allChanges: els.map((e, i) => ({ ...rev(e), authorSeq: i, value: `v${i}` })) });
const NONE = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [] };
const ELSEWHERE = tcOf('po');
const IN_HOST = tcOf('ph');
const UNLOCATED = tcOf('zz1', 'zz2');
const TRACK_ON = { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] };

const para = (text, id) => ({ kind: 'paragraph', text, engineInternalId: id, numbering: { present: false }, hyperlinks: [], props: {} });
const FMT = { numFmt: 'decimal', lvlText: '%1.', lvlJc: 'left' };
const listItem = (text, numId = 'n1') => ({ text, numbering: { present: true, level: 0, numId, format: FMT, levelFormats: [1, 1, 1, 1, 1, 1, 1, 1, 1] } });
const CC = { tag: 't1', type: 'checkbox', checkboxChecked: false, paragraph: 'cc host', lock: null, text: '' };

// each spec: the step, and a primary builder (host block id `ph`, a bystander block id `po`)
const SPECS = {
  add_bookmark: {
    step: { intent: 'add_bookmark', selector: { text: 'host text' }, name: 'bm1' },
    primary: tc => ({ blocks: [para('host text', 'ph'), para('other text', 'po')], document: { trackChanges: tc, protection: PROT, bookmarks: [], inMainBody: true } }),
    family: rich,
  },
  add_link: {
    step: { intent: 'add_link', selector: { text: 'host text' }, url: 'x-link-target' },
    primary: tc => ({ blocks: [para('host text', 'ph'), para('other text', 'po')], document: { trackChanges: tc, protection: PROT, bookmarks: [], inMainBody: true } }),
    family: rich,
  },
  set_numbering: {
    step: { intent: 'set_numbering', selector: { text: 'item A' }, start: 5 },
    primary: tc => ({ blocks: [{ kind: 'list', ordered: true, engineInternalId: 'ph', items: [listItem('item A')] }, para('other text', 'po')], document: { trackChanges: tc, protection: PROT } }),
    family: numbering,
  },
  set_content_control_value: {
    step: { intent: 'set_content_control_value', selector: { tag: 't1' }, value: true },
    primary: tc => ({ blocks: [para('cc host', 'ph'), para('other text', 'po')], document: { trackChanges: tc, protection: PROT, contentControls: [CC] } }),
    family: ccv,
  },
};
const opOf = intent => { const p = planOperations({ steps: [SPECS[intent].step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const INTENTS = Object.keys(SPECS);

test('the anchored exemption list is exactly the four intents, disjoint from the earlier lists, all target-gated, all in the fresh-session list', () => {
  assert.deepEqual([...m.PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS].sort(), [...INTENTS].sort());
  for (const other of [m.PENDING_REVISIONS_EXEMPT_DOC_INTENTS, m.PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, m.PENDING_REVISIONS_EXEMPT_INSERT_INTENTS, m.PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS, m.PENDING_REVISIONS_EXEMPT_TABLE_INTENTS]) {
    assert.equal(m.PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS.filter(i => other.includes(i)).length, 0);
  }
  for (const i of INTENTS) { assert.ok(m.PENDING_REVISIONS_TARGET_GATED_INTENTS.includes(i), i); assert.ok(m.PENDING_REVISIONS_EXEMPT_ALL_INTENTS.includes(i), i); }
});

for (const intent of INTENTS) {
  const { primary, family } = SPECS[intent];
  test(`${intent}: a clean-state fixture reaches APPLY (control -- the fixture and the step shape are real)`, () => {
    const r = docxAdapter.classifyOperation(primary(NONE), opOf(intent));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });
  test(`${intent}: a pending change located OUTSIDE the target's host does not stop it -- through the adapter AND through the family's own gate copy`, () => {
    assert.equal(docxAdapter.classifyOperation(primary(ELSEWHERE), opOf(intent)).state, 'APPLY', 'adapter-level');
    const fam = family.classify(primary(ELSEWHERE), opOf(intent));
    assert.equal(fam.state, 'APPLY', `family-level: ${JSON.stringify(fam.evidence)}`);
  });
  test(`${intent}: a pending change located IN the target's host is refused BEFORE dispatch, named target-in-pending-change, with the host`, () => {
    const r = docxAdapter.classifyOperation(primary(IN_HOST), opOf(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'target-in-pending-change');
    assert.deepEqual(r.evidence.hostBlockIndexes, [0]);
    const fam = family.classify(primary(IN_HOST), opOf(intent));
    assert.equal(fam.evidence.reason, 'target-in-pending-change', 'the family-level copy refuses the same way');
  });
  test(`${intent}: a pending change that cannot be LOCATED is refused BEFORE dispatch, named pending-revision-location-unproven, with the unlocated count`, () => {
    const r = docxAdapter.classifyOperation(primary(UNLOCATED), opOf(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
    assert.equal(r.evidence.unresolvedCount, 2);
  });
  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document STILL refuses (adapter and family)`, () => {
    const r = docxAdapter.classifyOperation(primary(TRACK_ON), opOf(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    // GH #479 U11.2c-A opened add_link under track mode ON through the word /10 tracked Bridge capability: the adapter steps aside and the FAMILY decides -- on a runtime that does not carry it (this fixture has no
    // internalGate) it refuses with its own named reason. The other anchored intents keep the blanket refusal.
    assert.equal(r.evidence.reason, intent === 'add_link' ? 'docx-hyperlink-add-tracked-bridge-runtime-not-proven' : 'document-track-changes-on-unsupported');
  });
  test(`${intent}: the document-protection gate still wins first`, () => {
    const p = primary(ELSEWHERE); p.document.protection = { present: true, edit: 'readOnly', enforcement: true, rawEdit: 3 };
    assert.equal(docxAdapter.classifyOperation(p, opOf(intent)).evidence.reason, 'document-protected');
  });
  test(`${intent}: L3 -- the family's own verifyPreservation names a changed revision count, and an unreadable count as unmeasured`, () => {
    const op = opOf(intent);
    const lost = family.verifyPreservation(op, { primary: primary(tcOf('po', 'po2', 'po3', 'po4')) }, { primary: primary(tcOf('po', 'po2')) });
    assert.equal(lost.ok, false);
    assert.equal(lost.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
    const same = family.verifyPreservation(op, { primary: primary(ELSEWHERE) }, { primary: primary(ELSEWHERE) });
    assert.equal(same.evidence.pendingRevisionPreservation.reason, 'pending-revisions-unchanged-by-signature');
    assert.equal(same.evidence.pendingRevisionPreservation.beforeCount, 1);
    const unread = family.verifyPreservation(op, { primary: primary(ELSEWHERE) }, { primary: { ...primary(ELSEWHERE), document: { ...primary(ELSEWHERE).document, trackChanges: undefined } } });
    assert.equal(unread.evidence.pendingRevisionPreservation.unmeasured, true);
  });
}

test('RED CONTROL: a still-closed intent (rewrite_paragraph) keeps the blanket refusal on the same pending-revisions document', () => {
  const p = planOperations({ steps: [{ intent: 'rewrite_paragraph', selector: { text: 'host text' }, text: 'new' }] });
  assert.equal(p.ok, true);
  const r = docxAdapter.classifyOperation(SPECS.add_bookmark.primary(UNLOCATED), p.operations[0]);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('add_bookmark now carries an L3 (PRIMITIVE_INTEGRAL): a clean document passes it, so no existing caller sees a new failure', () => {
  const op = opOf('add_bookmark');
  assert.equal(op.preservationMode, 'PRIMITIVE_INTEGRAL');
  const clean = rich.verifyPreservation(op, { primary: SPECS.add_bookmark.primary(NONE) }, { primary: SPECS.add_bookmark.primary(NONE) });
  assert.equal(clean.ok, true);
});

test('set_numbering host: every list block on the target\'s numbering is a host (the level format is shared), a block on ANOTHER numbering is not', () => {
  const blocks = [
    { kind: 'list', engineInternalId: 'la', items: [listItem('item A', 'n1')] },
    { kind: 'list', engineInternalId: 'lb', items: [listItem('item B', 'n1')] },
    { kind: 'list', engineInternalId: 'lc', items: [listItem('item C', 'n2')] },
    para('plain', 'pp'),
  ];
  assert.deepEqual(m.numberingHostBlocks({ blocks }, 'n1'), [0, 1]);
  assert.deepEqual(m.numberingHostBlocks({ blocks }, 'n2'), [2]);
  assert.deepEqual(m.numberingHostBlocks({ blocks }, null), []);
  const primary = tc => ({ blocks, document: { trackChanges: tc, protection: PROT } });
  const op = opOf('set_numbering');
  assert.equal(docxAdapter.classifyOperation(primary(tcOf('lb')), op).evidence.reason, 'target-in-pending-change', 'a change in a SIBLING item of the same numbering refuses');
  assert.equal(docxAdapter.classifyOperation(primary(tcOf('lc')), op).state, 'APPLY', 'a change on another numbering does not');
});

test('textHostBlocks: paragraph, list item and table cell texts are hosts; an empty text has none', () => {
  const blocks = [para('same', 'a'), { kind: 'list', items: [{ text: 'same' }] }, { kind: 'table', rows: [[{ text: 'same' }, { text: 'x' }]] }, para('other', 'b')];
  assert.deepEqual(m.textHostBlocks({ blocks }, 'same'), [0, 1, 2]);
  assert.deepEqual(m.textHostBlocks({ blocks }, ''), []);
});
