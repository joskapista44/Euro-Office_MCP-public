'use strict';

/**
 * GH #430/#481 (parent #370): set_note_numbering. Through GH #430, this intent was refused
 * UNCONDITIONALLY by DOCX_CONSTRAINTS_ALL's own entry, pre-dispatch (GH #412 LIVE CONFIRMED: no
 * public setter on ApiDocument or ApiSection, at either level) -- that refusal is now LIFTED
 * (GH #481 U1-U1d measured an INTERNAL write path; U2 wires it through the word /10 Document
 * Server Bridge, note-numbering-write.cjs). This file replaces the old
 * "always-REFUSED_SHAPE" tests with the new planner-level contract: scope/kind required,
 * sectionIndex required only for scope 'section', numFmt/numRestart restricted to their measured/
 * supported value sets, pos restricted by kind. `validateDocxWriteRequest` itself never dispatches
 * (true of every intent, not special to this one) -- a well-formed step now plans successfully
 * here; whether the runtime actually carries the Bridge capability is a driver-level, in-session
 * question (docx-driver.cjs's own gh481-notes-numbering-write-runtime-not-proven refusal), out of
 * this file's scope.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { validateDocxWriteRequest, DOCX_STEP_SCHEMAS, DOCX_CONSTRAINTS } = require('../../src/server/docx-write-tools.cjs');
const { DOCX_WRITE_ALLOWLIST } = require('../../src/server/write-tools.cjs');

const FILE = '1';
const task = steps => ({ fileId: FILE, task: { steps } });

test('set_note_numbering is on the allowlist and schema-validated', () => {
  assert.ok(DOCX_WRITE_ALLOWLIST.includes('set_note_numbering'));
  assert.ok(DOCX_STEP_SCHEMAS.set_note_numbering);
  assert.ok(DOCX_CONSTRAINTS.set_note_numbering);
});

test('a well-formed section-scope step plans successfully (the unconditional refusal is lifted)', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: 'lowerRoman', numStart: 3, numRestart: 'eachSect', pos: 'beneathText' }]));
  assert.equal(v.ok, true, v.reason);
  assert.equal(v.plannedOperations, 1);
});

test('a well-formed document-scope step plans successfully, and does NOT take sectionIndex', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'document', kind: 'endnote', numFmt: 'decimal', pos: 'docEnd' }]));
  assert.equal(v.ok, true, v.reason);
});

test('a single field alone (any of the four) is enough to plan, for both kinds', () => {
  for (const kind of ['footnote', 'endnote']) {
    for (const field of ['numFmt', 'numStart', 'numRestart']) {
      const value = field === 'numStart' ? 5 : (field === 'numFmt' ? 'decimal' : 'continuous');
      const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 1, kind, [field]: value }]));
      assert.equal(v.ok, true, `${kind}.${field}: ${v.reason}`);
    }
  }
});

test('missing scope is REFUSED_SHAPE (schema: scope is required)', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', kind: 'footnote', numFmt: 'decimal' }]));
  assert.equal(v.ok, false);
  assert.equal(v.code, 'REFUSED_SHAPE');
  assert.match(v.reason, /scope/);
});

test('missing kind is REFUSED_SHAPE (schema: kind is required)', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, numFmt: 'decimal' }]));
  assert.equal(v.ok, false);
  assert.equal(v.code, 'REFUSED_SHAPE');
});

test('no field at all (numFmt/numStart/numRestart/pos all absent) is REFUSED_SHAPE, named', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote' }]));
  assert.equal(v.ok, false);
  assert.equal(v.code, 'REFUSED_SHAPE');
  assert.match(v.reason, /requires at least one of/);
});

test('scope "section" without sectionIndex is REFUSED_SHAPE, named', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', kind: 'footnote', numFmt: 'decimal' }]));
  assert.equal(v.ok, false);
  assert.equal(v.code, 'REFUSED_SHAPE');
  assert.match(v.reason, /sectionIndex/);
});

test('scope "document" WITH sectionIndex is REFUSED_SHAPE, named (document scope applies to every section)', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'document', sectionIndex: 0, kind: 'footnote', numFmt: 'decimal' }]));
  assert.equal(v.ok, false);
  assert.equal(v.code, 'REFUSED_SHAPE');
  assert.match(v.reason, /does not take sectionIndex/);
});

test('an unknown scope/kind value is REFUSED_SHAPE at the schema level', () => {
  const badScope = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'bogus', sectionIndex: 0, kind: 'footnote', numFmt: 'decimal' }]));
  assert.equal(badScope.ok, false);
  assert.equal(badScope.code, 'REFUSED_SHAPE');
  const badKind = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'bogus', numFmt: 'decimal' }]));
  assert.equal(badKind.ok, false);
  assert.equal(badKind.code, 'REFUSED_SHAPE');
});

test('an unsupported numFmt/numRestart value is REFUSED_SHAPE, named (never a guessed engine code)', () => {
  const v1 = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: 'ordinalText' }]));
  assert.equal(v1.ok, false);
  assert.equal(v1.code, 'REFUSED_SHAPE');
  assert.match(v1.reason, /numFmt/);
  const v2 = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numRestart: 'bogus' }]));
  assert.equal(v2.ok, false);
  assert.equal(v2.code, 'REFUSED_SHAPE');
  assert.match(v2.reason, /numRestart/);
});

test('pos is refused, named, when it does not belong to the requested kind -- NEVER silently accepted (the engine itself was measured to silently clamp a cross-kind value, GH #481 U1d)', () => {
  const footnoteWithEndnotePos = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', pos: 'docEnd' }]));
  assert.equal(footnoteWithEndnotePos.ok, false);
  assert.equal(footnoteWithEndnotePos.code, 'REFUSED_SHAPE');
  assert.match(footnoteWithEndnotePos.reason, /pos "docEnd" is not valid for kind "footnote"/);
  const endnoteWithFootnotePos = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'endnote', pos: 'beneathText' }]));
  assert.equal(endnoteWithFootnotePos.ok, false);
  assert.equal(endnoteWithFootnotePos.code, 'REFUSED_SHAPE');
  assert.match(endnoteWithFootnotePos.reason, /pos "beneathText" is not valid for kind "endnote"/);
});

test('pos IS accepted for its own kind -- both measured values, both kinds', () => {
  for (const [kind, values] of [['footnote', ['pageBottom', 'beneathText']], ['endnote', ['docEnd', 'sectEnd']]]) {
    for (const pos of values) {
      const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind, pos }]));
      assert.equal(v.ok, true, `${kind}/${pos}: ${v.reason}`);
    }
  }
});

test('schema still catches an unknown field, with its own (non-REFUSED_SHAPE) code', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: 'decimal', bogus: 'x' }]));
  assert.equal(v.ok, false);
  assert.notEqual(v.code, 'REFUSED_SHAPE');
});

test('next to an otherwise-valid step, a malformed set_note_numbering step refuses the WHOLE task (named step index)', () => {
  const v = validateDocxWriteRequest(task([{ intent: 'set_core_properties', title: 'A new title' }, { intent: 'set_note_numbering', scope: 'section', kind: 'footnote', numFmt: 'decimal' }]));
  assert.equal(v.ok, false);
  assert.equal(v.code, 'REFUSED_SHAPE');
  assert.equal(v.stepIndex, 1);
});
