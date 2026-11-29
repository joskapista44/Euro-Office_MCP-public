'use strict';

/**
 * GH #428 B3: the document-wide pre-dispatch refusal every DOCX write operation gets, BEFORE
 * `adapterTrackChangesGate` (GH #418), for the document's own write-protection state
 * (`protectionRefusal`, src/adapters/docx/families/paragraph-lookup.cjs; `adapterProtectionGate`,
 * src/adapters/docx/adapter.cjs) and the `document.protection` normalization it reads
 * (`protectionOf`, src/adapters/docx/inventory.cjs). Offline only -- no DS session;
 * `primary.document.protection` is a plain object this test builds by hand, exactly the shape
 * inventory.cjs's own `protectionOf` would produce from a real driver read.
 *
 * The SAME undefined/null/malformed structure `docx-gh418-track-changes-gate.test.cjs` already
 * proves for `trackChangesRefusal` -- mirrored here, not re-derived:
 *   present: true    refuses `document-protected`, named by the measured edit mode -- checked FIRST
 *   present: false   NOT a refusal here; falls through (the NEXT family's/adapter's own gate decides)
 *   anything else    (undefined=never asked, null document, a non-object/malformed `protection`
 *                     field, or its own whole-value 'UNOBSERVABLE:<reason>' string) is either "not
 *                     even attempted" (undefined -> null, no refusal) or a confirmed-failed read
 *                     (`protection-state-unobservable`, fail-closed, never a silent pass)
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { protectionRefusal, trackChangesRefusal } = require('../../src/adapters/docx/families/paragraph-lookup.cjs');
const { protectionOf } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const { protectionSummaryOf } = require('../../src/server/read-tools.cjs');
const { internalGateOf, propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const runtime = require('../../src/core/runtime-identity.cjs');

const PROTECTED = (edit, rawEdit) => ({ present: true, edit, enforcement: true, rawEdit });
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const primaryWith = p => ({ document: p === undefined ? {} : { protection: p } });

// ---- protectionOf (inventory normalizer) -------------------------------------------------------

test('protectionOf: undefined (never attempted) stays undefined, never manufactured into an UNOBSERVABLE claim', () => {
  assert.equal(protectionOf(undefined), undefined);
});

test('protectionOf: an existing UNOBSERVABLE:<reason> string passes through unchanged', () => {
  assert.equal(protectionOf('UNOBSERVABLE:runtime-not-verified'), 'UNOBSERVABLE:runtime-not-verified');
});

test('protectionOf: the four measured modes, unprotected, and the unmeasured edit=2/unknown shape all pass through unchanged', () => {
  for (const [edit, rawEdit] of [['comments', 0], ['forms', 1], ['readOnly', 3], ['trackedChanges', 4], ['unknown', 2]]) {
    assert.deepEqual(protectionOf(PROTECTED(edit, rawEdit)), PROTECTED(edit, rawEdit));
  }
  assert.deepEqual(protectionOf(UNPROTECTED), UNPROTECTED);
});

test('protectionOf: a malformed shape (wrong types, an unmapped edit string) becomes the named UNOBSERVABLE string, never a passing default', () => {
  for (const bad of [{}, { present: 'yes' }, { present: true, edit: 'readonly' }, { present: true, edit: 'readOnly', enforcement: 1 }, { present: true, edit: 'readOnly', enforcement: true, rawEdit: '3' }, 42, null]) {
    assert.equal(protectionOf(bad), 'UNOBSERVABLE:protection: malformed shape', JSON.stringify(bad));
  }
});

// ---- protectionRefusal (write-side gate) -------------------------------------------------------

test('a document never asked about protection (undefined) is not refused -- backward compatibility', () => {
  assert.equal(protectionRefusal({ document: {} }), null);
  assert.equal(protectionRefusal({ document: undefined }), null);
  assert.equal(protectionRefusal({ blocks: [] }), null, 'the document key absent entirely');
  assert.equal(protectionRefusal(null), null);
  assert.equal(protectionRefusal(undefined), null);
});

// REVISION (review decision on this card, point 1, v2): document === null is a FAILED DOCUMENT
// read, not a failed PROTECTION read -- this gate deliberately does NOT refuse on it (returns
// null), the same way trackChangesRefusal's own sibling case is NOT escalated to the adapter level
// (see adapterTrackChangesGate's own residual-boundary comment). The six pre-existing tests that
// simulate document:null to reach their own, more specific family reason (e.g. bookmarks-unreadable)
// depend on this NOT firing here.
test('document === null (a genuinely failed DOCUMENT read, not a protection-field read) is NOT refused by this gate -- a different, family-specific reason must win', () => {
  assert.equal(protectionRefusal({ document: null }), null);
});

test('a non-object, non-null document (malformed shape) is likewise NOT refused by this gate, same reasoning', () => {
  for (const doc of [42, 'not-an-object', [], true]) {
    assert.equal(protectionRefusal({ document: doc }), null, JSON.stringify(doc));
  }
});

test("the field's own whole-value UNOBSERVABLE string (a missing/unverified runtime or a shape mismatch) refuses, same reason", () => {
  const r = protectionRefusal(primaryWith('UNOBSERVABLE:runtime-not-verified'));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'protection-state-unobservable');
});

test('POSITIVE CONTROL: a confirmed-unprotected document (present:false) is not refused', () => {
  assert.equal(protectionRefusal(primaryWith(UNPROTECTED)), null);
});

test('the four MEASURED edit modes each refuse document-protected, named by editType, rawEdit NOT included', () => {
  for (const [edit, rawEdit] of [['comments', 0], ['forms', 1], ['readOnly', 3], ['trackedChanges', 4]]) {
    const r = protectionRefusal(primaryWith(PROTECTED(edit, rawEdit)));
    assert.equal(r.state, 'FAIL_CLOSED', edit);
    assert.deepEqual(r.evidence, { reason: 'document-protected', editType: edit }, edit);
  }
});

test('an unmeasured edit mode (edit:"unknown") refuses document-protected too, WITH rawEdit so the caller sees the real number', () => {
  const r = protectionRefusal(primaryWith(PROTECTED('unknown', 2)));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.deepEqual(r.evidence, { reason: 'document-protected', editType: 'unknown', rawEdit: 2 });
});

// ---- adapterProtectionGate ordering vs adapterTrackChangesGate (the GH #418 interplay, review point 3) -----------

const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'A', text: 'x' }] } };
const CLEAN_TC = { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
// a sentinel op that THROWS if ever reached (familyFor({}) -> familyOf(undefined) -> throws) -- the
// cleanest possible proof that a gate refused BEFORE any family-specific classify() ran at all.
const UNREACHABLE_OP = {};

test('unprotected + pending revisions: classifyOperation falls through to document-has-pending-revisions (the #418 gate), protection gate does not block it', () => {
  const primary = { document: { protection: UNPROTECTED, trackChanges: PENDING_TC } };
  const r = docxAdapter.classifyOperation(primary, UNREACHABLE_OP);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('protected + pending revisions: classifyOperation refuses document-protected FIRST -- the protection gate wins, #418\'s gate is never reached', () => {
  const primary = { document: { protection: PROTECTED('readOnly', 3), trackChanges: PENDING_TC } };
  const r = docxAdapter.classifyOperation(primary, UNREACHABLE_OP);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected');
});

test('protected + clean track-changes: still refuses document-protected -- the protection gate alone is sufficient', () => {
  const primary = { document: { protection: PROTECTED('forms', 1), trackChanges: CLEAN_TC } };
  const r = docxAdapter.classifyOperation(primary, UNREACHABLE_OP);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected');
});

test('unprotected + clean track-changes: classifyOperation reaches familyFor (the sentinel throws) -- both document-wide gates correctly pass through', () => {
  const primary = { document: { protection: UNPROTECTED, trackChanges: CLEAN_TC } };
  assert.throws(() => docxAdapter.classifyOperation(primary, UNREACHABLE_OP));
});

test('preflightDecisive: document-protected and protection-state-unobservable are BOTH decisive, the same way document-has-pending-revisions already is', () => {
  assert.equal(docxAdapter.preflightDecisive([], {}, { reason: 'document-protected' }), true);
  assert.equal(docxAdapter.preflightDecisive([], {}, { reason: 'protection-state-unobservable' }), true);
  assert.equal(docxAdapter.preflightDecisive([], {}, { reason: 'document-has-pending-revisions' }), true, 'GH #418 unchanged');
  assert.equal(docxAdapter.preflightDecisive([], {}, { reason: 'some-unrelated-reason' }), false);
});

// ---- protectionSummaryOf (read_text's/read_formatting's own document-level summary) --------------

test('protectionSummaryOf: undefined (never read) -> null; present:true -> the field verbatim minus a redundant rawEdit; edit:"unknown" keeps rawEdit', () => {
  assert.equal(protectionSummaryOf({}), null);
  // document itself null/absent (the SAME short-circuit trackChangesSummaryOf's own sibling test
  // relies on): falls to the malformed-shape placeholder, NOT null -- "the document read failed
  // entirely" is a different state than "protection was never asked about on a real document".
  assert.deepEqual(protectionSummaryOf(null), { present: null, edit: null, enforcement: null });
  assert.deepEqual(protectionSummaryOf({ protection: UNPROTECTED }), { present: false, edit: null, enforcement: null });
  assert.deepEqual(protectionSummaryOf({ protection: PROTECTED('readOnly', 3) }), { present: true, edit: 'readOnly', enforcement: true });
  assert.deepEqual(protectionSummaryOf({ protection: PROTECTED('unknown', 2) }), { present: true, edit: 'unknown', enforcement: true, rawEdit: 2 });
  assert.deepEqual(protectionSummaryOf({ protection: 'UNOBSERVABLE:runtime-not-verified' }), { present: null, edit: null, enforcement: null });
});

// ---- missing capability (a pre-/7 runtime): the driver-side gate degrades to UNOBSERVABLE -------

const WORD6_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_6);
const WORD7_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_7);

test('a pre-/7 runtime (the capability does not exist there yet) never even names the capability id in the generated body -- the field falls back to UNOBSERVABLE:runtime-not-verified, never a guessed "not protected"', () => {
  assert.equal(internalGateOf(WORD6_ID).documentProtectionBridge, false);
  const body = propertyQuery({ documentProtectionState: false, documentProtectionUnavailable: 'runtime-not-verified' });
  assert.ok(!body.includes('docx.document.protection.read/v1'), 'the capability id must not even appear in the generated script');
  assert.ok(body.includes('docInfo.protection = "UNOBSERVABLE:runtime-not-verified"'));
});

test('on the verified /7 runtime the generated body DOES name the capability id -- the opt-in default', () => {
  assert.equal(internalGateOf(WORD7_ID).documentProtectionBridge, true);
  const body = propertyQuery({ documentProtectionState: true });
  assert.ok(body.includes('docx.document.protection.read/v1'));
});

test('an explicit opt-out (includeDocumentProtection: false) also omits the capability id, same as the runtime-not-verified case', () => {
  const body = propertyQuery({ documentProtectionState: false, documentProtectionUnavailable: 'not-requested' });
  assert.ok(!body.includes('docx.document.protection.read/v1'));
  assert.ok(body.includes('docInfo.protection = "UNOBSERVABLE:not-requested"'));
});

// REVISION (review decision on this card, point 1, v2): trackChangesRefusal and protectionRefusal
// deliberately DIVERGE on a failed DOCUMENT read -- trackChangesRefusal still fires (document===null
// IS a fact about the document's own track-changes axis, same as before); protectionRefusal does
// NOT (a failed document read says nothing about the protection FIELD specifically -- the family's
// own, more specific reason must win there). They agree only on undefined (never attempted).
test('trackChangesRefusal and protectionRefusal: undefined agrees (both null); a failed document read diverges (trackChanges still fires, protection deliberately does not)', () => {
  assert.equal(trackChangesRefusal({ document: undefined }), null);
  assert.equal(protectionRefusal({ document: undefined }), null);
  for (const doc of [null, 42, []]) {
    assert.notEqual(trackChangesRefusal({ document: doc }), null, JSON.stringify(doc));
    assert.equal(protectionRefusal({ document: doc }), null, JSON.stringify(doc));
  }
});
