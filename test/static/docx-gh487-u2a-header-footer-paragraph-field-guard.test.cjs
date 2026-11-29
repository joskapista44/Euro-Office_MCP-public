'use strict';

/**
 * GH #487 U2a: a production LIVE finding, not a hypothesis -- paragraph-mode
 * edit_footer on a PAGE-field-only footer paragraph was `APPLIED` on the deployed 1.2.0-d28f8cbb
 * (L1/L3 PASS), with the new text landing inside the field's own cached-result run. The field is
 * re-evaluated on the next recalc/reopen, so the caller's text is silently lost -- a FALSE
 * success, measured in `#ref`'s U1b probe (ROUND1 `diagnosis.newTextLandedInFieldResultRun ===
 * true`). `paragraphGuard`'s own `textRunsCount === 1` check let it through because a COMPLEX
 * field's cached-result run carries non-empty text, the SAME shape as a real single text run.
 *
 * The fix: `paragraphGuard` now refuses a COMPLEX-field-bearing paragraph by name
 * (`header-footer-paragraph-has-field:complex`), BEFORE the text-run count check -- detected from
 * the SAME `inline[]` type tags (`fldChar`/`instrText`) families/text.cjs's own `rewrite_paragraph`
 * field guard already uses, reused, not re-guessed.
 *
 * NARROWED, NOT BROADENED: a first draft of this fix also refused on `pgNum` (a SIMPLE field).
 * That broke an EXISTING, PASSING acceptance test
 * (test/acceptance/gh289-docx-hf-paragraph-mode.test.cjs:56, "Page <PAGE>") that edits a literal
 * "Page " run sitting next to an EMPTY `pgNum` field run -- docx-driver.cjs's own measured comment
 * is that a simple field's run never carries readable text, so that shape cannot reproduce the LIVE
 * bug and was never at risk. The final fix triggers on `fldChar`/`instrText` ONLY. This is caught
 * below by running the FULL `npm test` suite, not just this file -- see the regression test at the
 * bottom for the SAME shape re-proven directly against `classify()`.
 *
 * RED (pre-fix) / GREEN (post-fix), confirmed manually (`git stash` the header-footer.cjs hunk,
 * rerun this file): the complex-field tests go from `APPLY` (the LIVE bug) to `FAIL_CLOSED`.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

// ---- fixtures (the SAME shape docx-gh317-header-footer-real-tab-candidate.test.cjs already uses) --

const DEFAULT_RUN_FORMAT = Object.freeze({ bold: false, italic: false, underline: false, strike: false, fontFamily: 'Calibri', fontSize: 11 });
const DEFAULTS = Object.freeze({ fontFamily: 'Calibri', fontSize: 11 });

function textRun(text) { return { text, ...DEFAULT_RUN_FORMAT }; }

function para(text, { inline = [], runs, format = { alignment: 'left' } } = {}) {
  return { text, format, runs: runs || [textRun(text)], inline };
}

function part(paras, overrides = {}) {
  return { paragraphs: paras.length, paras, simple: true, tables: [], withTables: false, ...overrides };
}

function onePartSection(footerDefault) {
  return { header: { default: null, even: null, title: null }, footer: { default: footerDefault, even: null, title: null }, titlePage: false, evenAndOdd: false };
}

function primaryOf(sectionsArr) {
  return { document: { sections: sectionsArr, defaultText: DEFAULTS } };
}

function planOp(step) {
  const r = hf.plan(step, 0);
  assert.ok(r.ok, `plan() should accept this step: ${r.detail}`);
  return r.operation;
}

// ---- the LIVE shape: a complex field's cached-result run carries non-empty text, same as a
// real text run -- "1" here, matching a maintainer's own measured introspection (#ref: runs 0/1/2/4
// empty, run 3 = "1", textRunsCount: 1). ---------------------------------------------------------

const COMPLEX_FIELD_PARAGRAPH = () => para('1', { inline: ['fldChar', 'instrText'], runs: [textRun(''), textRun(''), textRun(''), textRun('1'), textRun('')] });

test('classify, paragraph mode: a COMPLEX field (fldChar+instrText) paragraph is FAIL_CLOSED, named, BEFORE the text-run count would have let it through', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'ZQ new text' });
  const existing = part([COMPLEX_FIELD_PARAGRAPH()]);
  const primary = primaryOf([onePartSection(existing)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-has-field:complex');
});

test('NEGATIVE CONTROL (REGRESSION GUARD): a SIMPLE field (pgNum) sitting next to its own SEPARATE literal text run is still APPLY -- the exact shape test/acceptance/gh289-docx-hf-paragraph-mode.test.cjs already proves safe and working; the fix must not refuse it', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'Oldal' });
  // p.text is the ALREADY hfNorm()-ed paragraph text (inventory.cjs applies normKeepTabs() to it
  // before this family ever sees it) -- 'Page' (trimmed), while the RUN itself keeps its raw
  // trailing space ('Page '), the SAME shape a real normalized primary carries.
  const existing = part([para('Page', { inline: ['pgNum'], runs: [textRun('Page '), textRun('')] })]);
  const primary = primaryOf([onePartSection(existing)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('NEGATIVE CONTROL: a SIMPLE field with NO separate literal run still refuses, but via the PRE-EXISTING text-runs:0 reason, not the new has-field check -- the new check does not need to fire here', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'ZQ new text' });
  const existing = part([para('', { inline: ['pgNum'], runs: [textRun('')] })]);
  const primary = primaryOf([onePartSection(existing)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-text-runs:0');
});

test('NEGATIVE CONTROL: an ordinary single-run plain-text paragraph is UNAFFECTED -- still APPLY, not a new refusal', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'ZQ new text' });
  const existing = part([para('old text')]);
  const primary = primaryOf([onePartSection(existing)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('NEGATIVE CONTROL: a MIXED-formatting (two text runs) paragraph still refuses with ITS OWN pre-existing reason (text-runs:2), not the new field reason -- the ordering did not steal its message', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'ZQ new text' });
  const existing = part([para('bolditalic', { runs: [textRun('bold'), textRun('italic')] })]);
  const primary = primaryOf([onePartSection(existing)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-text-runs:2');
});

test('NEGATIVE CONTROL: a paragraph next to a TABLE in the SAME part (GH #289 H-05: table not counted) is still APPLY -- the field guard does not over-fire on table-adjacency', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'ZQ new text' });
  const existing = part([para('old text')], { withTables: true, tables: [{ at: 1, rows: [['cell']] }] });
  const primary = primaryOf([onePartSection(existing)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('replacementLoss / full mode: UNCHANGED by this fix -- a field on a 1-paragraph full-mode part still refuses via its OWN pre-existing reason (inline:pgNum), not the new paragraph-mode-only check', () => {
  const onePara = para('', { inline: ['pgNum'], runs: [textRun('')] });
  const loss = hf.replacementLoss(part([onePara]), DEFAULTS, undefined);
  assert.match(loss, /inline:pgNum/);
});

// ---- end-to-end through the REAL normalizeInventory() (the #481/#485 lesson: a field name must
// not be silently renamed between the raw driver read and what the guard reads) -------------------

function footerInventory(parasRaw) {
  const raw = { html: '<p>x</p>', paragraphs: [], document: { sections: [{ header: {}, footer: { default: {
    paragraphs: parasRaw.length, simple: true, withTables: false, tables: [], paras: parasRaw,
  } }, titlePage: false, evenAndOdd: false }] } };
  return normalizeInventory(raw);
}

test('end-to-end through normalizeInventory(): a raw driver-shaped complex-field footer paragraph still carries BOTH inline tags after normalization (no silent rename hides the field from the guard)', () => {
  const inv = footerInventory([{ text: '1', format: {}, runs: [{ text: '' }, { text: '' }, { text: '' }, { text: '1' }, { text: '' }], inline: ['fldChar', 'instrText'] }]);
  const normalizedPara = inv.document.sections[0].footer.default.paras[0];
  assert.deepEqual([...normalizedPara.inline], ['fldChar', 'instrText']);
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'ZQ new text' });
  const c = hf.classify(inv, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-has-field:complex');
});

test('end-to-end through normalizeInventory(): the "Page <PAGE>" simple-field shape (acceptance test parity) still normalizes to APPLY, not a refusal', () => {
  const inv = footerInventory([{ text: 'Page ', format: {}, runs: [{ text: 'Page ' }, { text: '' }], inline: ['pgNum'] }]);
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 1 }, text: 'Oldal' });
  const c = hf.classify(inv, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});
