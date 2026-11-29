'use strict';

/**
 * GH #481 (parent #370, a maintainer's own code-read, tracker c62a947e #ref): inventory.cjs's own
 * per-section normalization in `normalizeInventory()` names an EXPLICIT key list for the
 * returned section object -- the driver's own `s.noteNumbering` (docx-driver.cjs's propertyQuery,
 * GH #481 U2b) was never added to it, so every normalized section silently lost the field
 * regardless of what the driver itself observed. The SAME GH #470 v10 whitelist-drop class this
 * codebase has hit before (inventory.cjs's own `internalGateOf()`, see
 * docx-gh470-inventory-internal-gate-whitelist.test.cjs, the template this file follows).
 *
 * Every existing offline test for note-numbering-write.cjs (docx-gh481-u2b-note-numbering-write-
 * family.test.cjs) feeds classify()/verifyPrimitive() a HAND-BUILT `primary.document.sections`
 * array directly -- bypassing inventory.cjs's real normalization step entirely, which is exactly
 * why those tests stayed green while the real pipeline silently dropped the field. This file
 * instead drives the REAL pipeline: a driver-shaped payload -> inventory.cjs's
 * normalizeInventory() -> the resulting primary -> the family's classify()/verifyPrimitive().
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const fam = require('../../src/adapters/docx/families/note-numbering-write.cjs');

const FN_B = { numFmt: 'lowerRoman', numStart: 3, numRestart: 'eachSect', pos: 'beneathText' };
const EN_A = { numFmt: 'decimal', numStart: 1, numRestart: 'continuous', pos: 'docEnd' };

/** A driver-shaped section object, the SAME keys docx-driver.cjs's own propertyQuery per-section
 * object literal produces (index/header/footer/titlePage/evenAndOdd/noteNumbering/pageSetup). */
function driverSection(index, noteNumbering) {
  return { index, header: {}, footer: {}, titlePage: false, evenAndOdd: false, noteNumbering,
    pageWidth: 12240, pageHeight: 15840, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    columnsCount: 1, columnsSpaces: [], startPageNumber: 1, type: 'nextPage' };
}
/** The real pipeline: a driver-shaped payload, through normalizeInventory(), end to end. */
function primaryWithSections(sections) {
  const payload = { html: '<p>x</p>', document: { sections } };
  const inv = normalizeInventory(payload);
  assert.ok(inv, 'normalizeInventory must not reject this minimal payload');
  return { primary: inv };
}

test('END TO END: a driver-shaped section carrying noteNumbering, through inventory.cjs, resolves SATISFIED when the live read already matches -- not the FAIL_CLOSED the LIVE run found', () => {
  const op = fam.plan({ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: FN_B.numFmt, numStart: FN_B.numStart, numRestart: FN_B.numRestart, pos: FN_B.pos }, 0).operation;
  const { primary } = primaryWithSections([driverSection(0, { footnote: FN_B, endnote: EN_A })]);
  assert.deepEqual(primary.document.sections[0].noteNumbering, { footnote: FN_B, endnote: EN_A }, 'the field survives normalization, unlike before this fix');
  const c = fam.classify({ ...primary, internalGate: { notesNumberingWriteBridge: true } }, op);
  assert.equal(c.state, 'SATISFIED', JSON.stringify(c));
});

test('RED CONTROL: the OLD, narrower section whitelist (no noteNumbering key at all) reproduces exactly the LIVE bug -- observedAfter=[null], unavailable=none, target-mismatch', () => {
  // the pre-fix inventory.cjs section object literal, reproduced verbatim as a LOCAL function
  // (not re-exported, not reachable from outside this test) -- proves the test CAN discriminate
  // between the old and new shape, not just that the new shape happens to look right.
  function oldNarrowSectionOf(s) {
    return Object.freeze({ index: s.index, header: {}, footer: {}, titlePage: false, evenAndOdd: false,
      pageWidth: s.pageWidth, pageHeight: s.pageHeight, margins: { ...s.margins }, columnsCount: s.columnsCount, columnsSpaces: s.columnsSpaces, startPageNumber: s.startPageNumber, type: s.type });
  }
  const oldSection = oldNarrowSectionOf(driverSection(0, { footnote: FN_B, endnote: EN_A }));
  assert.equal('noteNumbering' in oldSection, false, 'the old shape never carried this key at all');
  const op = fam.plan({ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: FN_B.numFmt, numStart: FN_B.numStart, numRestart: FN_B.numRestart, pos: FN_B.pos }, 0).operation;
  const fakePrimaryOld = { document: { sections: [oldSection] }, internalGate: { notesNumberingWriteBridge: true } };
  const b = fam.noteNumberingState(fakePrimaryOld, op);
  assert.equal(b.done, false); assert.equal(b.unavailableReason, null);
  const verify = fam.verifyPrimitive(op, { primary: fakePrimaryOld }, { primary: fakePrimaryOld });
  assert.equal(verify.ok, false);
  assert.equal(verify.evidence.reason, 'notes-numbering-target-mismatch', 'with the old whitelist, this reproduces the exact LIVE receipt shape');
  assert.match(verify.evidence.detail, /observedAfter=\[null\]/);
  assert.match(verify.evidence.detail, /rawTypeAfter=\[\{"outer":"undefined","kind":"undefined"\}\]/);
  // and the REAL (fixed) pipeline, same input, does not:
  const { primary: fixedPrimary } = primaryWithSections([driverSection(0, { footnote: FN_B, endnote: EN_A })]);
  const fixedOp = fam.plan({ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: FN_B.numFmt, numStart: FN_B.numStart, numRestart: FN_B.numRestart, pos: FN_B.pos }, 0).operation;
  const fixedVerify = fam.verifyPrimitive(fixedOp, { primary: { ...fixedPrimary, internalGate: { notesNumberingWriteBridge: true } } }, { primary: { ...fixedPrimary, internalGate: { notesNumberingWriteBridge: true } } });
  assert.notEqual(fixedVerify.evidence.reason, 'notes-numbering-target-mismatch');
});

test('an UNAVAILABLE per-kind string survives normalization AS-IS, never coerced to a guessed object or dropped', () => {
  const { primary } = primaryWithSections([driverSection(0, { footnote: 'UNAVAILABLE:runtime-not-verified', endnote: EN_A })]);
  assert.equal(primary.document.sections[0].noteNumbering.footnote, 'UNAVAILABLE:runtime-not-verified');
  assert.deepEqual(primary.document.sections[0].noteNumbering.endnote, EN_A);
});

test('document-level noteNumberingDocument also survives normalization -- the SAME whitelist-drop class, a separate object literal in inventory.cjs (zero\'s own #ref follow-up ask)', () => {
  const payload = { html: '<p>x</p>', document: { sections: [driverSection(0, { footnote: FN_B, endnote: EN_A })], noteNumberingDocument: { footnote: FN_B, endnote: EN_A } } };
  const inv = normalizeInventory(payload);
  assert.deepEqual(inv.document.noteNumberingDocument, { footnote: FN_B, endnote: EN_A });
  // the driver's own whole-field fallback (a single string covering BOTH kinds) survives too, applied to both:
  const payloadUnavailable = { html: '<p>x</p>', document: { sections: [driverSection(0, { footnote: FN_B, endnote: EN_A })], noteNumberingDocument: 'UNAVAILABLE:bridge-unavailable' } };
  const invUnavailable = normalizeInventory(payloadUnavailable);
  assert.deepEqual(invUnavailable.document.noteNumberingDocument, { footnote: 'UNAVAILABLE:bridge-unavailable', endnote: 'UNAVAILABLE:bridge-unavailable' });
});
