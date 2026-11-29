'use strict';

/**
 * GH #487 U2 PRODUCT UNIT (internal tracker, a maintainer's kiosztás): the explicit run-level replace-list
 * op-shape for a multi-text-run header/footer paragraph in paragraph mode (`runs: [{index,text}]`,
 * `runsOf: <count>`). Each named run gets its OWN new text, in place; EVERY run's own formatting
 * stays UNCHANGED (the caller never requests formatting here -- no guessing, which is why the
 * EXISTING `text-runs:N` refusal exists at all for the single-text mode).
 *
 * MECHANISM measured LIVE (a maintainer's own U2/U2-b probe, comment #ref): Technique A (per-run
 * ClearContent + AddText in place) survives save+reopen with both runs' formatting and the
 * paragraph style intact. The SAME save-time engine artifact zero measured (an empty trailing
 * `<w:r></w:r>` added after save -- text-run count stays 2, total run count becomes 3) is
 * tolerated by `targetPartChanges`'s runs-mode branch (test 10 below), WITHOUT weakening the
 * existing single-text path's own run-properties comparison.
 *
 * Fixture: the SAME P3 shape as docx-gh487-u2a2-header-footer-run-shape-field-guard.test.cjs (the
 * GH #381 fixture paragraph, bold 'GH381fixture bold' + italic 'GH381fixture italic', copied
 * verbatim from a maintainer's real measured ZZ_HF_READ so the test exercises the actual shape, not a
 * simplified stand-in).
 *
 * RED/GREEN (as done for U2a/U2a2/U1b): these tests were run against the new code (GREEN), then
 * `git stash` of the header-footer.cjs + field-contract.cjs hunks and the same tests re-run (RED --
 * tests 1/2/9/10 fail: plan()/classify() throw or return the old two-way "text or lines" refusal
 * for `runs`; test 3/4/5/6/7 that assert FAIL_CLOSED/plan-rejection on the OLD code either throw
 * (field-contract.cjs rejects `runs`/`runsOf` as unsupported keys before plan() ever runs) or
 * pass vacuously for the wrong reason -- the discriminating ones are 1/2/9/10), then restored
 * (GREEN again, this file's current state).
 *
 * U2-c (internal tracker, a maintainer's LIVE finding): the PRODUCT_PATH LIVE round dispatched in-process,
 * bypassing the registered MCP tool's own JSON schema (DOCX_STEP_SCHEMAS in
 * src/server/docx-write-tools.cjs) -- which had no `runs`/`runsOf` properties and refused
 * UNKNOWN_FIELD. Tests 11-13 (below the targetPartChanges tests) exercise the REAL
 * `validateDocxWriteRequest` -- the actual, earlier gate a real caller hits first.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

const DEFAULTS = Object.freeze({ fontFamily: 'Times New Roman', fontSize: 11 });

function onePartSection(footerDefault, headerDefault = null) {
  return { header: { default: headerDefault, even: null, title: null }, footer: { default: footerDefault, even: null, title: null }, titlePage: false, evenAndOdd: false };
}
function primaryOf(sectionsArr) { return { document: { sections: sectionsArr, defaultText: DEFAULTS } }; }
function planOp(step) { const r = hf.plan(step, 0); assert.ok(r.ok, `plan() should accept this step: ${r.detail}`); return r.operation; }
function planRejected(step) { const r = hf.plan(step, 0); assert.equal(r.ok, false, `plan() should reject this step, got: ${JSON.stringify(r)}`); return r; }

// ---- a maintainer's OWN measured real paragraph objects (ZZ_HF_READ), copied verbatim from the U2a2 test --

const RUN_DEFAULTS = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 22, color: 'auto', hasDrawing: false };
const FORMAT = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 11, alignment: 'left', tabs: [] };

const P2_REAL = { text: '1', format: FORMAT, runs: ['', '', '', '1', ''].map(t => ({ ...RUN_DEFAULTS, text: t })), inline: [] };
const P3_REAL = { text: 'GH381fixture boldGH381fixture italic', format: { ...FORMAT, bold: undefined, italic: undefined }, runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture bold', bold: true }, { ...RUN_DEFAULTS, text: 'GH381fixture italic', italic: true }], inline: [] };

function footerPart(paras) { return { paragraphs: paras.length, simple: true, tables: [], withTables: false, paras }; }

// test 1/2/8: a 2-paragraph part (index 0 = P2-shaped field decoy -- unused by these specific
// tests but keeps the paragraph count realistic; the target is index 1, the P3 bold/italic shape)
function footerWithP3() { return footerPart([P2_REAL, P3_REAL]); }

test('1. POZ: a 2-run paragraph (GH381 P3 shape), runs: [{index:0, text}] changing just the bold run -> classify() APPLY', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'GH381fixture bold NEW' }], runsOf: 2 });
  const primary = primaryOf([onePartSection(footerWithP3())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.deepEqual(c.evidence.runs, [{ index: 0, text: 'GH381fixture bold NEW' }]);

  // After a simulated apply (run0's text changed, run1 unchanged) -- SATISFIED on the same request.
  const appliedP3 = { ...P3_REAL, text: 'GH381fixture bold NEWGH381fixture italic', runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture bold NEW', bold: true }, { ...RUN_DEFAULTS, text: 'GH381fixture italic', italic: true }] };
  const afterPrimary = primaryOf([onePartSection(footerPart([P2_REAL, appliedP3]))]);
  const c2 = hf.classify(afterPrimary, op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
  assert.equal(c2.evidence.proof, 'fresh-live-paragraph-runs-hold-the-text');
});

test('2. POZ: runs: [{index:0,...},{index:1,...}] changing BOTH runs in one request -> APPLY', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'bold NEW' }, { index: 1, text: 'italic NEW' }], runsOf: 2 });
  const primary = primaryOf([onePartSection(footerWithP3())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('3. NEG: runsOf mismatching the ACTUAL text-run count (runsOf: 3 on a 2-text-run paragraph) -> FAIL_CLOSED, named runs-count-mismatch:2', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'bold NEW' }], runsOf: 3 });
  const primary = primaryOf([onePartSection(footerWithP3())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-runs-count-mismatch:2');
});

test('4a. NEG: a run index out of range is refused at plan() time (not classify())', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 2, text: 'x' }], runsOf: 2 });
});

test('4b. NEG: a duplicate run index is refused at plan() time (not classify())', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'a' }, { index: 0, text: 'b' }], runsOf: 2 });
});

test('5. NEG (REGRESSION GUARD): the U2a2 field guard still fires FIRST on a field-bearing paragraph even when runs is given -- FAIL_CLOSED with the field reason, NOT APPLY', () => {
  // the REAL measured P2 shape (inline [], 5 runs, textRunsCount 1) -- the exact U2a2 fixture
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, runs: [{ index: 0, text: 'x' }], runsOf: 1 });
  const primary = primaryOf([onePartSection(footerPart([P2_REAL]))]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-run-shape-suspect-field');
});

test('6. NEG: runs combined with format is refused at plan() time', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'x' }], runsOf: 2, format: { bold: true } });
});

test('7. NEG: runs without paragraph is refused at plan() time', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, runs: [{ index: 0, text: 'x' }], runsOf: 2 });
});

test('8. NEG (REGRESSION GUARD, same class as U2a2\'s own): the EXISTING single-text paragraph mode on a 2-run paragraph is STILL refused exactly as before (text-runs:2)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, text: 'ZQ new text' });
  const primary = primaryOf([onePartSection(footerWithP3())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-text-runs:2');
});

// ---- end-to-end through the REAL normalizeInventory() -------------------------------------------

function footerInventory(parasRaw) {
  const raw = { html: '<p>x</p>', paragraphs: [], document: { sections: [{ header: {}, footer: { default: {
    paragraphs: parasRaw.length, simple: true, withTables: false, tables: [], paras: parasRaw,
  } }, titlePage: false, evenAndOdd: false }] } };
  return normalizeInventory(raw);
}

test('9. end-to-end through REAL normalizeInventory(): a raw driver-shaped 2-run paragraph (no field tags), confirm the normalized inline/runs shape, then classify() -> APPLY', () => {
  const raw = { text: 'bold texitalic tex', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'bold tex', bold: true }, { ...RUN_DEFAULTS, text: 'italic tex', italic: true }], inline: [] };
  const inv = footerInventory([raw]);
  const normalized = inv.document.sections[0].footer.default.paras[0];
  assert.deepEqual([...normalized.inline], []);
  assert.equal(normalized.runs.filter(r => r.text !== '').length, 2);
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, runs: [{ index: 0, text: 'bold tex NEW' }], runsOf: 2 });
  const c = hf.classify(inv, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

// ---- the save-artifact tolerance, direct ---------------------------------------------------------

test('10a. targetPartChanges (runs mode): a before-paragraph of 2 runs (bold+italic) and an after-paragraph of 3 runs (same two, text changed on index 0, PLUS a trailing EMPTY run) -> no preservation violation', () => {
  const op = { paragraphIndex: 0, runs: [{ index: 0, text: 'GH381fixture bold NEW' }], runsOf: 2 };
  const before = { paragraphs: 1, paras: [P3_REAL], tables: [] };
  const afterP3 = { ...P3_REAL, runs: [
    { ...RUN_DEFAULTS, text: 'GH381fixture bold NEW', bold: true },
    { ...RUN_DEFAULTS, text: 'GH381fixture italic', italic: true },
    { ...RUN_DEFAULTS, text: '' }, // the engine's own save-time trailing empty <w:r></w:r>
  ] };
  const after = { paragraphs: 1, paras: [afterP3], tables: [] };
  assert.deepEqual(hf.targetPartChanges(before, after, op), []);
});

test('10b. targetPartChanges (NON-runs mode, REGRESSION GUARD): the EXISTING single-text path still flags a run-count mismatch the same way it always would, for an analogous single-text scenario with an added empty run', () => {
  const op = { paragraphIndex: 0 };
  const P0 = { text: 'GH381fixture plain paragraph', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture plain paragraph' }], inline: [] };
  const before = { paragraphs: 1, paras: [P0], tables: [] };
  const afterP0 = { ...P0, text: 'GH381fixture plain paragraph NEW', runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture plain paragraph NEW' }, { ...RUN_DEFAULTS, text: '' }] };
  const after = { paragraphs: 1, paras: [afterP0], tables: [] };
  const changes = hf.targetPartChanges(before, after, op);
  assert.ok(changes.includes('paragraph-0-run-properties'), JSON.stringify(changes));
});

// ---- U2-c (internal tracker): the REAL MCP tool-level schema (validateDocxWriteRequest) -----------
//
// a maintainer's LIVE finding: the PRODUCT_PATH round's own `writeViaProductDocx` dispatches in-process
// through withSession/docxAdapter/createExecutor, which SKIPS the registered tool's own JSON
// schema (DOCX_STEP_SCHEMAS in src/server/docx-write-tools.cjs) -- a real MCP caller would hit
// `validateDocxWriteRequest` FIRST, and that schema had no `runs`/`runsOf` properties at all
// (additionalProperties: false), so it refused UNKNOWN_FIELD before header-footer.cjs's own plan()
// ever ran. field-contract.cjs's STEP_KEYS (a SEPARATE, later gate) was updated in the prior round;
// the tool schema is a THIRD, EARLIER gate, and it was missed. These tests exercise the real
// function, not a re-derivation of its rules, so a regression here is caught at the actual gate.
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

function writeReq(step) {
  return validateDocxWriteRequest({ fileId: '123', task: { id: 't0', steps: [{ id: 's0', ...step }] } });
}

test('11. the real validateDocxWriteRequest accepts an edit_footer step carrying runs/runsOf (RED before this round: UNKNOWN_FIELD on `runs`; GREEN now)', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'bold NEW' }], runsOf: 2 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.task.steps[0].runs[0].text, 'bold NEW');
  assert.equal(r.task.steps[0].runsOf, 2);
});

test('12. the real validateDocxWriteRequest accepts an edit_header step carrying runs/runsOf too (same schema shape as edit_footer)', () => {
  const r = writeReq({ intent: 'edit_header', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, runs: [{ index: 0, text: 'x' }, { index: 1, text: 'y' }], runsOf: 2 });
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('13a. NEG: the real validateDocxWriteRequest refuses runs combined with text, by name (header-footer.cjs\'s own plan() rule, surfaced through the real schema+dispatch path)', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, text: 'y', runs: [{ index: 0, text: 'x' }], runsOf: 2 });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.ok(String(r.reason).includes('requires exactly one of text, lines, or runs'), JSON.stringify(r));
});

test('13b. NEG: the real validateDocxWriteRequest still refuses an UNKNOWN field (regression guard: additionalProperties:false on edit_footer is unaffected by adding runs/runsOf)', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'y', zsirafMezo: 'probe-value' });
  assert.equal(r.ok, false, JSON.stringify(r));
});
