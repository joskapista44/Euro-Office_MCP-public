'use strict';

/**
 * GH #479 U9.2 (parent #467 kiosztás -- a U9.1 LIVE probe saját
 * mérésének a termékbe emelése): the 6 list-family intents (apply_list, set_list_level,
 * set_list_type, indent_list_item, outdent_list_item, remove_list) no longer sit under the
 * document-wide `document-has-pending-revisions` blanket refusal -- UNLIKE GH #479 U8.2's comment
 * family (full exemption from BOTH reasons), this exemption is narrower: `document-track-changes-
 * on-unsupported` is NOT touched, so a list write on a track-mode-on document still refuses, named
 * (U9.1's own LIVE finding: 5 of the 6 intents write silently, UNTRACKED, under track mode, and
 * `remove_list` creates an UNKNOWN new revision -- the opposite of the measured-harmless case the
 * pending-revisions exemption is built on). Paired with a new protective check at the family's
 * verify layer (see docx-gh479-u9.2-list-pending-revision-preservation.test.cjs, same card).
 *
 * v4 (zero code review #ref, a real bug v3 missed): the list family has a SECOND, independent
 * copy of the document-wide gate, inside its own `classify()` (every EXACT_PARAGRAPH_LOOKUP-based
 * family has this -- the comment family does NOT, which is why the adapter-level exemption alone
 * was enough for GH #479 U8.2). v3's fixtures gave `classifyInner` an UNREADABLE target (no
 * `numbering` field at all), so `classifyInner` itself failed closed FIRST with an unrelated
 * reason (`list-state-unreadable`) and the family's OWN track-gate copy never ran -- v3's
 * `notEqual(reason, 'document-has-pending-revisions')` assertion passed for the WRONG reason, on
 * the UNFIXED code. v4 gives every fixture a REAL, readable target the family can actually
 * classify, and asserts `state === 'APPLY'` -- the only assertion that actually exercises
 * list.cjs's own gate-copy, and the one that would have caught this exact regression.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const list = require('../../src/adapters/docx/families/list.cjs');

const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'A', text: 'x' }] } };
const TRACK_ON_TC = { trackModeOn: true, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const PROTECTED = { present: true, edit: 'readOnly', enforcement: true, rawEdit: 3 };

// MEASURED live (list-level probe, 2026-09-25, reused from list.cjs's own LEVEL_FORMAT_TYPE):
// format id 5 is bullet at every level -- a fresh CreateNumbering('bullet') has every one of its
// 9 levels bullet-typed (list.cjs's own `project()` apply_list comment), so an all-5 `levelFormats`
// array is a faithful, minimal fixture for a bullet list seeded exactly like apply_list would.
const BULLET_LEVEL_FORMATS = Object.freeze(Array(9).fill(5));

const plainBlock = text => ({ kind: 'paragraph', text, numbering: { present: false } });
const listedBlock = (text, level, numId = 'n1') => ({ kind: 'list', ordered: false, items: [{ text, numbering: { present: true, level, numId, levelFormats: BULLET_LEVEL_FORMATS } }] });

const P_APPLY = 'GH479U9.2 apply target';
const P_LEVEL = 'GH479U9.2 level target';
const P_INDENT = 'GH479U9.2 indent target';
const P_OUTDENT = 'GH479U9.2 outdent target';
const P_TYPE = 'GH479U9.2 type target';
const P_REMOVE = 'GH479U9.2 remove target';

// One real op + its own readable target block, per intent -- `terminal` set to the state the op
// is EXPECTED to leave (never the current state, so the SATISFIED short-circuit in classifyInner
// never fires and the real classify path always runs).
const CASES = {
  apply_list: {
    block: plainBlock(P_APPLY),
    op: { id: 's0', intent: 'apply_list', selector: { text: P_APPLY }, type: 'bullet', level: 0, terminal: { type: 'bullet', level: 0 }, preservationMode: 'PRIMITIVE_INTEGRAL' },
  },
  set_list_level: {
    block: listedBlock(P_LEVEL, 0),
    op: { id: 's0', intent: 'set_list_level', selector: { text: P_LEVEL }, level: 2, terminal: { type: 'bullet', level: 2 }, preservationMode: 'PRIMITIVE_INTEGRAL' },
  },
  indent_list_item: {
    block: listedBlock(P_INDENT, 0),
    op: { id: 's0', intent: 'indent_list_item', selector: { text: P_INDENT }, terminal: { type: 'bullet', level: 1 }, preservationMode: 'PRIMITIVE_INTEGRAL' },
  },
  outdent_list_item: {
    block: listedBlock(P_OUTDENT, 1),
    op: { id: 's0', intent: 'outdent_list_item', selector: { text: P_OUTDENT }, terminal: { type: 'bullet', level: 0 }, preservationMode: 'PRIMITIVE_INTEGRAL' },
  },
  set_list_type: {
    block: listedBlock(P_TYPE, 0),
    op: { id: 's0', intent: 'set_list_type', selector: { text: P_TYPE }, type: 'numbered', terminal: { type: 'numbered', level: 0 }, preservationMode: 'PRIMITIVE_INTEGRAL' },
  },
  // remove_list ALSO needs `primary.internalGate.numberingRemoveBridge === true` (M11.5d.4's own
  // runtime guard, list.cjs's `removalRefusal`) -- without it classifyInner itself fails closed
  // (`docx-numbering-remove-bridge-write-runtime-not-proven`) BEFORE the family's track-gate copy
  // is even reached, which would silently pass this test for the wrong reason again.
  remove_list: {
    block: listedBlock(P_REMOVE, 0),
    op: { id: 's0', intent: 'remove_list', selector: { text: P_REMOVE }, terminal: { type: 'normal', level: null }, preservationMode: 'PRIMITIVE_INTEGRAL' },
    internalGate: { numberingRemoveBridge: true },
  },
};

const primaryFor = (c, tc) => ({ blocks: [c.block], document: { trackChanges: tc, protection: UNPROTECTED }, ...(c.internalGate ? { internalGate: c.internalGate } : {}) });

for (const [intent, c] of Object.entries(CASES)) {
  test(`classifyOperation: ${intent} on a PENDING-REVISIONS document with a REAL, readable target reaches APPLY -- not the blanket refusal, and not list.cjs's OWN track-gate copy either`, () => {
    const primary = primaryFor(c, PENDING_TC);
    const r = docxAdapter.classifyOperation(primary, c.op);
    assert.equal(r.state, 'APPLY', `expected APPLY, got ${r.state} (${JSON.stringify(r.evidence)})`);
  });

  test(`classifyOperation: ${intent} directly through list.cjs's own classify() (bypassing the adapter gate) ALSO reaches APPLY on a PENDING-REVISIONS document`, () => {
    const primary = primaryFor(c, PENDING_TC);
    const r = list.classify(primary, c.op);
    assert.equal(r.state, 'APPLY', `the family's OWN gate copy must honor the same exemption -- got ${r.state} (${JSON.stringify(r.evidence)})`);
  });

  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document ${intent === 'remove_list' ? 'now reaches APPLY (GH #479 U11.3d opened it, tracked bracket)' : 'STILL refuses document-track-changes-on-unsupported -- U9.2 does not touch this reason'}`, () => {
    const primary = primaryFor(c, TRACK_ON_TC);
    const r = docxAdapter.classifyOperation(primary, c.op);
    if (intent === 'remove_list') { assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence)); return; }
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported', `${intent} must still carry the blanket reason under track mode`);
  });

  test(`classifyOperation: adapterProtectionGate still wins FIRST for ${intent} too -- the exemption does not touch protection`, () => {
    const primary = primaryFor(c, PENDING_TC);
    primary.document.protection = PROTECTED;
    const r = docxAdapter.classifyOperation(primary, c.op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-protected', 'protection gate runs before the track-changes gate, unaffected by the exemption');
  });
}

test('RED CONTROL: a plain rewrite_paragraph on a pending-revisions document still refuses document-has-pending-revisions -- the list exemption is scoped to the 6 list intents only', () => {
  const rewriteOp = { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const primary = { blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], document: { trackChanges: PENDING_TC, protection: UNPROTECTED } };
  const r = docxAdapter.classifyOperation(primary, rewriteOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyOperation: apply_list on a CLEAN document (0 pending revisions, track mode off) is entirely unaffected -- still reaches APPLY', () => {
  const CLEAN_TC = { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
  const primary = primaryFor(CASES.apply_list, CLEAN_TC);
  const r = docxAdapter.classifyOperation(primary, CASES.apply_list.op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});
