'use strict';

/**
 * GH #487 U4 PRODUCT UNIT (internal tracker, a maintainer's kiosztás): `edit_header`/`edit_footer`'s
 * full-part `lines` mode gets a new, explicit acknowledgment -- `keep: ['table']` -- for a part
 * that ALSO holds a table. Each EXISTING non-table paragraph is reused IN PLACE (its own single
 * text run gets ClearContent + AddText with the corresponding new line, in order) -- no element
 * is ever removed or created, so the table (and its position) stays structurally untouched.
 * Without `keep`, a table-holding part is STILL refused by the EXISTING
 * `header-footer-not-plain-paragraphs-of-runs` check, unchanged.
 *
 * MECHANISM measured LIVE across three rounds on this same card (U4 probe, comment #ref; U4-b,
 * #ref; U4-c, #ref, which fixed U4-b's own harness bug -- ClearContent is a RUN-level method,
 * not paragraph-level): reuse-in-place through save+reopen, independent WebDAV refetch, confirming
 * the stored order (table position unchanged, via `at`), the table's own cell content unchanged,
 * and the new text landed -- on BOTH the table-last fixture (1 existing paragraph) and the
 * both-sides fixture (2 existing paragraphs, one on each side of the table). a maintainer's own LIVE PASS,
 * comment #ref.
 *
 * GH #487 U5 (tracker 95f80946, a maintainer's kiosztás): `lines.length` MAY now differ from the part's own
 * non-table paragraph count (test 3, below, UPDATED from its own U4-era "always a named refusal" to
 * the new APPLY it LIVE-measured) -- MORE: the extra ones are INSERTED (Copy() of the structurally
 * last existing paragraph, format inherited, + AddElement); FEWER: the excess ones are DELETED
 * (ApiParagraph.Delete()). A to-be-DELETED paragraph that holds a field is STILL a named refusal
 * (test 3b, new) -- the SAME field-safety discipline U4's own tests 10/11 already cover for the
 * REUSED prefix, now additionally covering the DELETED suffix.
 *
 * RED/GREEN (as done for every prior round on this card): these tests were run against the new
 * code (GREEN), then `git stash` of the header-footer.cjs hunks and the same tests re-run (RED --
 * the discriminating tests on `keep`/`classify` fail; plan()-level NEG tests and regression guards
 * stay green on the old code too, since those assert behavior U5 does not touch), then restored
 * (GREEN again, this file's current state).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const DEFAULTS = Object.freeze({ fontFamily: 'Times New Roman', fontSize: 11 });

function onePartSection(footerDefault, headerDefault = null) {
  return { header: { default: headerDefault, even: null, title: null }, footer: { default: footerDefault, even: null, title: null }, titlePage: false, evenAndOdd: false };
}
function primaryOf(sectionsArr) { return { document: { sections: sectionsArr, defaultText: DEFAULTS } }; }
function planOp(step) { const r = hf.plan(step, 0); assert.ok(r.ok, `plan() should accept this step: ${r.detail}`); return r.operation; }
function planRejected(step) { const r = hf.plan(step, 0); assert.equal(r.ok, false, `plan() should reject this step, got: ${JSON.stringify(r)}`); return r; }

const RUN_DEFAULTS = Object.freeze({ bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 22, color: 'auto', hasDrawing: false });
const FORMAT = Object.freeze({ bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 11, alignment: 'left', tabs: [] });

// the REAL measured shapes (U4's own fixtures): footer-table.docx (1 paragraph BEFORE the table)
// and footer-table-both-sides.docx (1 BEFORE, 1 AFTER).
const P_BEFORE = Object.freeze({ text: 'GH487fixture table both-sides before', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'GH487fixture table both-sides before' }], inline: [] });
const P_AFTER = Object.freeze({ text: 'GH487fixture table both-sides after', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'GH487fixture table both-sides after' }], inline: [] });
const P_PLAIN = Object.freeze({ text: 'GH487fixture plain paragraph', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'GH487fixture plain paragraph' }], inline: [] });
// the U2a2 REAL measured field shape (a maintainer's own ZZ_HF_READ, copied verbatim from the U2a2 test).
const P_FIELD = Object.freeze({ text: '1', format: FORMAT, runs: ['', '', '', '1', ''].map(t => ({ ...RUN_DEFAULTS, text: t })), inline: [] });
const P_MIXED = Object.freeze({ text: 'GH381fixture boldGH381fixture italic', format: { ...FORMAT, bold: undefined, italic: undefined }, runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture bold', bold: true }, { ...RUN_DEFAULTS, text: 'GH381fixture italic', italic: true }], inline: [] });

function tableLastPart() { return { paragraphs: 1, simple: false, withTables: true, tables: [{ at: 1, rows: [['GH487fixture table cell']] }], paras: [P_PLAIN] }; }
function bothSidesPart() { return { paragraphs: 2, simple: false, withTables: true, tables: [{ at: 1, rows: [['GH487fixture both-sides table cell']] }], paras: [P_BEFORE, P_AFTER] }; }

test('1. POZ: table-last shape (1 existing paragraph before a 1x1 table) -- plan+classify APPLY', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['GH487fixture table-last NEW'], keep: ['table'] });
  const primary = primaryOf([onePartSection(tableLastPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.deepEqual(c.evidence.keep, ['table']);

  // after a simulated apply -- SATISFIED on the same request
  const appliedPart = { ...tableLastPart(), paras: [{ ...P_PLAIN, text: 'GH487fixture table-last NEW', runs: [{ ...RUN_DEFAULTS, text: 'GH487fixture table-last NEW' }] }] };
  const afterPrimary = primaryOf([onePartSection(appliedPart)]);
  const c2 = hf.classify(afterPrimary, op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
  assert.equal(c2.evidence.proof, 'fresh-live-part-paragraphs-hold-the-lines-table-kept');
});

test('2. POZ: both-sides shape (2 existing paragraphs, one on each side of the table) -- APPLY', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['new before', 'new after'], keep: ['table'] });
  const primary = primaryOf([onePartSection(bothSidesPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('2a. GH #487 U5, POZ: 1 -> 3 (insert), then SATISFIED on the AFTER state that includes the engine\'s own trailing empty paragraph (table-last, so it ends up trailing)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a', 'b', 'c'], keep: ['table'] });
  const primary = primaryOf([onePartSection(tableLastPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const mk = t => ({ ...P_PLAIN, text: t, runs: [{ ...RUN_DEFAULTS, text: t }] });
  const appliedPart = { ...tableLastPart(), paragraphs: 4, paras: [mk('a'), mk('b'), mk('c'), { ...P_PLAIN, text: '', runs: [] }] };
  const afterPrimary = primaryOf([onePartSection(appliedPart)]);
  const c2 = hf.classify(afterPrimary, op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
});

test('2b. GH #487 U5, POZ: 2 -> 1 (delete), SATISFIED on the AFTER state (both-sides -> the kept \'before\' only, table NOT trailing, no extra paragraph)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['new before'], keep: ['table'] });
  const primary = primaryOf([onePartSection(bothSidesPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const appliedPart = { paragraphs: 1, simple: false, withTables: true, tables: [{ at: 1, rows: [['GH487fixture both-sides table cell']] }], paras: [{ ...P_BEFORE, text: 'new before', runs: [{ ...RUN_DEFAULTS, text: 'new before' }] }] };
  const afterPrimary = primaryOf([onePartSection(appliedPart)]);
  const c2 = hf.classify(afterPrimary, op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
});

test('2c. GH #487 U5, direct keepTableTerminal: exact match (no extra paragraph) is still terminal, unchanged from U4', () => {
  const part = { withTables: true, paras: [{ text: 'x' }, { text: 'y' }] };
  assert.equal(hf.keepTableTerminal(part, { lines: ['x', 'y'] }), true);
});

test('2d. GH #487 U5, direct keepTableTerminal: exactly one trailing EMPTY paragraph beyond lines.length is terminal (the engine artifact)', () => {
  const part = { withTables: true, paras: [{ text: 'x' }, { text: '' }] };
  assert.equal(hf.keepTableTerminal(part, { lines: ['x'] }), true);
});

test('2e. GH #487 U5, direct keepTableTerminal: a trailing NON-empty extra paragraph is NEVER terminal -- a real loss, not the known artifact', () => {
  const part = { withTables: true, paras: [{ text: 'x' }, { text: 'y' }] };
  assert.equal(hf.keepTableTerminal(part, { lines: ['x'] }), false);
});

test('3. GH #487 U5, POZ (UPDATED from U4-era FAIL_CLOSED): more lines than the part\'s own non-table paragraph count -> APPLY (insert)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a', 'b', 'c'], keep: ['table'] });
  const primary = primaryOf([onePartSection(tableLastPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.deepEqual(c.evidence.keep, ['table']);
});

test('3a. GH #487 U5, POZ: fewer lines than the part\'s own non-table paragraph count -> APPLY (delete)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['new before'], keep: ['table'] });
  const primary = primaryOf([onePartSection(bothSidesPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('3b. GH #487 U5, NEG: a to-be-DELETED (excess) paragraph holding a field refuses by name, never silently destroyed', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a'], keep: ['table'] });
  const part = { paragraphs: 2, simple: false, withTables: true, tables: [{ at: 2, rows: [['cell']] }], paras: [P_PLAIN, P_FIELD] };
  const primary = primaryOf([onePartSection(part)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-table-delete-run-shape-suspect-field:1');
});

test('4. NEG: keep without lines (keep + text) is refused at plan() time', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'x', keep: ['table'] });
});

test('5. NEG: keep combined with format is refused at plan() time', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['table'], format: { bold: true } });
});

// GH #487 U6: `['image']` moved OUT of this test (it is now a SUPPORTED kind -- see
// docx-gh487-u6-product-keep-image-field.test.cjs) and in as its own REGRESSION GUARD below
// (test 6b), asserting the OPPOSITE of what this test asserted before U6: that it is now ACCEPTED.
test('6. NEG: a malformed keep value (not exactly [\'table\']) is refused at plan() time', () => {
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['chart'] });
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: [] });
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['table', 'table'] });
  // GH #487 U6: a combination of two otherwise-valid kinds is NOT (yet) supported -- the card's
  // own technique probe never exercised one, and keepDescriptor's own doc comment names this as
  // a deliberate scope boundary, not an oversight.
  planRejected({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['table', 'image'] });
});

test('6b. GH #487 U6 REGRESSION GUARD: keep: [\'image\'] and keep: [\'field\'] -- refused by test 6 BEFORE U6 -- are now ACCEPTED at plan() time, each as its own, single, frozen kind', () => {
  const opImg = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['image'] });
  assert.deepEqual(opImg.keep, ['image']);
  const opFld = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['field'] });
  assert.deepEqual(opFld.keep, ['field']);
});

test('7. NEG (REGRESSION GUARD): WITHOUT keep, a table-holding part is STILL refused via the EXISTING header-footer-not-plain-paragraphs-of-runs -- unchanged', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'] });
  const primary = primaryOf([onePartSection(tableLastPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'header-footer-not-plain-paragraphs-of-runs');
});

test('8. NEG: zero tables present but keep is given -> FAIL_CLOSED, named no-table-present', () => {
  // the requested text must NOT already equal the existing paragraph's -- otherwise classifyCore's
  // own `s.done` shortcut (SATISFIED before shapeGuard ever runs, a PRE-EXISTING, family-wide
  // characteristic unrelated to this guard) would fire first and mask the very check this test
  // means to isolate.
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['GH487fixture plain paragraph NEW'], keep: ['table'] });
  const plainPart = { paragraphs: 1, simple: true, withTables: false, tables: [], paras: [P_PLAIN] };
  const primary = primaryOf([onePartSection(plainPart)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-table-no-table-present');
});

test('9. NEG: TWO tables present -> FAIL_CLOSED, named table-count:2', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a'], keep: ['table'] });
  const twoTablePart = { paragraphs: 1, simple: false, withTables: true, tables: [{ at: 0, rows: [['x']] }, { at: 2, rows: [['y']] }], paras: [P_PLAIN] };
  const primary = primaryOf([onePartSection(twoTablePart)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-table-table-count:2');
});

test('10. NEG (REGRESSION GUARD): a field-bearing paragraph among the targets refuses by the U2a2 field-shape reason, NOT a count/run-shape guess', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a', 'b'], keep: ['table'] });
  const part = { paragraphs: 2, simple: false, withTables: true, tables: [{ at: 2, rows: [['cell']] }], paras: [P_PLAIN, P_FIELD] };
  const primary = primaryOf([onePartSection(part)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-table-run-shape-suspect-field:1');
});

test('11. NEG (REGRESSION GUARD): a multi-run paragraph (GH381 P3 shape) among the targets refuses by name, per-paragraph index included', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a', 'b'], keep: ['table'] });
  const part = { paragraphs: 2, simple: false, withTables: true, tables: [{ at: 2, rows: [['cell']] }], paras: [P_PLAIN, P_MIXED] };
  const primary = primaryOf([onePartSection(part)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-table-text-runs:1:2');
});

// ---- targetPartChangesKeepTable, direct ----------------------------------------------------------

test('12a. targetPartChangesKeepTable: text-only change on every paragraph, table unchanged -> no violations', () => {
  const before = { paras: [P_BEFORE, P_AFTER], tables: [{ at: 1, rows: [['cell']] }] };
  const afterP = [
    { ...P_BEFORE, text: 'new before', runs: [{ ...RUN_DEFAULTS, text: 'new before' }] },
    { ...P_AFTER, text: 'new after', runs: [{ ...RUN_DEFAULTS, text: 'new after' }] },
  ];
  const after = { paras: afterP, tables: [{ at: 1, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['new before', 'new after'] }), []);
});

test('12b. targetPartChangesKeepTable: the table\'s own position (`at`) changing AT THE SAME COUNT (no insert/delete requested) is flagged by name, not guessed at expected=before.at', () => {
  const before = { paras: [P_BEFORE, P_AFTER], tables: [{ at: 1, rows: [['cell']] }] };
  const after = { paras: [P_BEFORE, P_AFTER], tables: [{ at: 0, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['new before', 'new after'] }), ['table-position:expected=1,got=0']);
});

test('12g. GH #487 U5 round 3, POZ: inserting 2 paragraphs BEFORE the table (table-last shape) shifts `at` by exactly +2 -- the EXPECTED shift, not a flagged regression', () => {
  const before = { paras: [P_PLAIN], tables: [{ at: 1, rows: [['cell']] }] };
  const mk = t => ({ ...P_PLAIN, text: t, runs: [{ ...RUN_DEFAULTS, text: t }] });
  const after = { paras: [mk('a'), mk('b'), mk('c')], tables: [{ at: 3, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['a', 'b', 'c'] }), []);
});

test('12h. GH #487 U5 round 3, NEG: the SAME insert, but `at` lands somewhere OTHER than the derived expectation -- flagged by name with both numbers, never silently accepted or collapsed to a generic reason', () => {
  const before = { paras: [P_PLAIN], tables: [{ at: 1, rows: [['cell']] }] };
  const mk = t => ({ ...P_PLAIN, text: t, runs: [{ ...RUN_DEFAULTS, text: t }] });
  const after = { paras: [mk('a'), mk('b'), mk('c')], tables: [{ at: 4, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['a', 'b', 'c'] }), ['table-position:expected=3,got=4']);
});

test('12i. GH #487 U5 round 3, POZ: deleting 1 paragraph BEFORE the table (table-last shape, 3 -> 1) shifts `at` by exactly -2', () => {
  const mk = t => ({ ...P_PLAIN, text: t, runs: [{ ...RUN_DEFAULTS, text: t }] });
  const before = { paras: [mk('a'), mk('b'), mk('c')], tables: [{ at: 3, rows: [['cell']] }] };
  const after = { paras: [mk('a-new')], tables: [{ at: 1, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['a-new'] }), []);
});

test('12j. GH #487 U5 round 3, POZ: deleting the paragraph AFTER the table (both-sides shape) does NOT shift `at` at all', () => {
  const before = { paras: [P_BEFORE, P_AFTER], tables: [{ at: 1, rows: [['cell']] }] };
  const after = { paras: [{ ...P_BEFORE, text: 'new before', runs: [{ ...RUN_DEFAULTS, text: 'new before' }] }], tables: [{ at: 1, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['new before'] }), []);
});

test('12c. targetPartChangesKeepTable: a paragraph\'s own formatting changing (text aside) is flagged', () => {
  const before = { paras: [P_BEFORE], tables: [{ at: 1, rows: [['cell']] }] };
  const after = { paras: [{ ...P_BEFORE, runs: [{ ...RUN_DEFAULTS, text: P_BEFORE.text, bold: true }] }], tables: [{ at: 1, rows: [['cell']] }] };
  const changes = hf.targetPartChangesKeepTable(before, after, { lines: [P_BEFORE.text] });
  assert.ok(changes.includes('paragraph-0-run-properties'), JSON.stringify(changes));
});

test('12d. GH #487 U5: targetPartChangesKeepTable accepts ONE genuinely-empty trailing paragraph beyond lines.length (the engine\'s own table-ending normalization)', () => {
  const before = { paras: [P_PLAIN], tables: [{ at: 1, rows: [['cell']] }] };
  const after = { paras: [{ ...P_PLAIN, text: 'new', runs: [{ ...RUN_DEFAULTS, text: 'new' }] }, { ...P_PLAIN, text: '', runs: [] }], tables: [{ at: 1, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['new'] }), []);
});

test('12e. GH #487 U5: targetPartChangesKeepTable flags a trailing extra that is NOT empty -- a real loss, never silently accepted', () => {
  const before = { paras: [P_PLAIN], tables: [{ at: 1, rows: [['cell']] }] };
  const after = { paras: [{ ...P_PLAIN, text: 'new', runs: [{ ...RUN_DEFAULTS, text: 'new' }] }, { ...P_PLAIN, text: 'not empty', runs: [{ ...RUN_DEFAULTS, text: 'not empty' }] }], tables: [{ at: 1, rows: [['cell']] }] };
  assert.deepEqual(hf.targetPartChangesKeepTable(before, after, { lines: ['new'] }), ['unexpected-trailing-paragraph-not-empty']);
});

test('12f. GH #487 U5: targetPartChangesKeepTable flags a newly-INSERTED paragraph whose format was NOT inherited from the source', () => {
  const before = { paras: [P_PLAIN], tables: [{ at: 1, rows: [['cell']] }] };
  const after = { paras: [P_PLAIN, { ...P_PLAIN, text: 'b', runs: [{ ...RUN_DEFAULTS, text: 'b' }], format: { ...P_PLAIN.format, bold: true } }], tables: [{ at: 1, rows: [['cell']] }] };
  const changes = hf.targetPartChangesKeepTable(before, after, { lines: [P_PLAIN.text, 'b'] });
  assert.ok(changes.includes('paragraph-1-format-not-inherited'), JSON.stringify(changes));
});

// ---- end-to-end through the REAL normalizeInventory() -------------------------------------------

function footerInventory(parasRaw, tablesRaw) {
  const raw = { html: '<p>x</p>', paragraphs: [], document: { sections: [{ header: {}, footer: { default: {
    paragraphs: parasRaw.length, simple: false, withTables: true, tables: tablesRaw, paras: parasRaw,
  } }, titlePage: false, evenAndOdd: false }] } };
  return normalizeInventory(raw);
}

test('13. end-to-end through REAL normalizeInventory(): a raw driver-shaped table-last part, classify() -> APPLY', () => {
  const inv = footerInventory([P_PLAIN], [{ at: 1, rows: [['GH487fixture table cell']] }]);
  const normalized = inv.document.sections[0].footer.default;
  assert.equal(normalized.paras.length, 1);
  assert.equal(normalized.tables.length, 1);
  assert.equal(normalized.tables[0].at, 1);
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['new text'], keep: ['table'] });
  const c = hf.classify(inv, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

// ---- the REAL MCP tool schema (validateDocxWriteRequest) -- the U2-c lesson, applied up front ----

function writeReq(step) {
  return validateDocxWriteRequest({ fileId: '123', task: { id: 't0', steps: [{ id: 's0', ...step }] } });
}

test('14. the real validateDocxWriteRequest accepts an edit_footer step carrying lines/keep', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a', 'b'], keep: ['table'] });
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('15a. NEG: the real validateDocxWriteRequest refuses keep+text, by name', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'x', keep: ['table'] });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.ok(String(r.reason).includes('keep requires lines'), JSON.stringify(r));
});

test('15b. NEG: the real validateDocxWriteRequest refuses a malformed keep value at the SCHEMA layer', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['chart'] });
  assert.equal(r.ok, false, JSON.stringify(r));
});

// GH #487 U6 REGRESSION GUARD: `['image']` is no longer the malformed example above -- confirm the
// SCHEMA layer now accepts it (and `['field']`) too, matching test 6b's plan()-level assertion.
test('15b2. GH #487 U6: the real validateDocxWriteRequest accepts keep: [\'image\'] and keep: [\'field\'] at the SCHEMA layer', () => {
  const rImg = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['image'] });
  assert.equal(rImg.ok, true, JSON.stringify(rImg));
  const rFld = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x'], keep: ['field'] });
  assert.equal(rFld.ok, true, JSON.stringify(rFld));
});

test('15c. NEG (REGRESSION GUARD): the real validateDocxWriteRequest still refuses an UNKNOWN field', () => {
  const r = writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, text: 'x', zsirafMezo: 'probe-value' });
  assert.equal(r.ok, false, JSON.stringify(r));
});

// ---- GH #487 U5 kor2 (a maintainer's LIVE finding #ref): commandBody's generated keep:table script,
// run through a minimal engine stub (never against the real DS -- these are the two bugs zero
// found LIVE, reproduced here offline so a regression trips `node --test`, not only a future LIVE
// run). The stub covers exactly what the keep:table INSERT branch calls: GetDocument/GetSections/
// GetFooter/GetElement(s)/Copy/ClearContent/AddText/AddElement -- nothing else in this family's
// generated script is exercised by these two rounds.

const vm = require('node:vm');

/** A footer part with ONE existing paragraph + a table (table-last). `GetElement(i)` returns a
 * BRAND-NEW wrapper object on EVERY call, even for the SAME index -- the SAME documented engine
 * behavior image-insert.cjs/table-insert.cjs already cite for the body (a maintainer's own LIVE finding
 * #ref, point 1) -- so an identity walk done AFTER capturing a reference can never succeed.
 * `withAddElement: false` reproduces the SECOND bug's precondition (point 2) without needing a
 * second stub shape. */
function makeKeepTableFooterStub(paragraphText, { withAddElement = true } = {}) {
  const state = { text: paragraphText, addElementCalls: [] };
  const wrapParagraph = () => {
    const run = {
      GetText: () => state.text,
      ClearContent: () => { state.text = ''; },
      AddText: (t) => { state.text = t; },
    };
    return {
      GetClassType: () => 'paragraph',
      GetElementsCount: () => 1,
      GetElement: (j) => (j === 0 ? run : null),
      // a real ApiParagraph.Copy() clones the paragraph's CURRENT run text (and formatting) --
      // the copy's own run must start non-empty, mirroring the source, or a count-filter keyed on
      // "has text" would see a FRESH stub-only artifact, not the real engine's own behavior.
      Copy: () => {
        state.copyRun = { text: state.text };
        state.copyRun.GetText = () => state.copyRun.text;
        state.copyRun.ClearContent = () => { state.copyRun.text = ''; };
        state.copyRun.AddText = (t) => { state.copyRun.text = t; };
        return { GetClassType: () => 'paragraph', GetElementsCount: () => 1, GetElement: (j) => (j === 0 ? state.copyRun : null) };
      },
    };
  };
  const table = { GetClassType: () => 'table' };
  const part = {
    GetElementsCount: () => 2,
    GetElement: (i) => (i === 0 ? wrapParagraph() : i === 1 ? table : null),
  };
  if (withAddElement) part.AddElement = (index, element) => { state.addElementCalls.push({ index }); return true; };
  return { part, state };
}

function runKeepTableCommandBody(meta, footerPart) {
  const body = hf.commandBody(meta);
  const Api = { GetDocument: () => ({ GetSections: () => [{ GetFooter: (_variant, create) => (create ? null : footerPart) }] }) };
  const ctx = vm.createContext({ Api });
  new vm.Script(`(function(){${body}})()`).runInContext(ctx);
}

test('16. GH #487 U5 kor2, REGRESSION GUARD: INSERT with a FRESH-wrapper-per-GetElement engine stub (the real engine\'s own behavior) still inserts -- v1\'s identity walk would have silently no-op\'d here', () => {
  const { part, state } = makeKeepTableFooterStub('original');
  const meta = { part: 'footer', variant: 'default', sectionIndex: 0, sectionCount: 1, create: false, activate: false, lines: ['new0', 'new1'], keep: ['table'], keepExistingCount: 1, inheritedBy: [] };
  runKeepTableCommandBody(meta, part);
  assert.equal(state.text, 'new0', 'the reused paragraph\'s own run should hold the first line');
  assert.equal(state.addElementCalls.length, 1, `AddElement should have been called once for the one extra line, got ${JSON.stringify(state.addElementCalls)}`);
  assert.equal(state.addElementCalls[0].index, 1, 'insertAt must be the captured raw index (0) + 1, computed from the SAME initial scan, never an identity walk');
  assert.equal(state.copyRun && state.copyRun.text, 'new1', 'the inserted copy\'s own run should hold the second line');
});

test('17. GH #487 U5 kor2, REGRESSION GUARD: INSERT with NO AddElement on the part leaves the REUSED prefix UNTOUCHED -- no partial mutation when a later precondition fails', () => {
  const { part, state } = makeKeepTableFooterStub('original', { withAddElement: false });
  const meta = { part: 'footer', variant: 'default', sectionIndex: 0, sectionCount: 1, create: false, activate: false, lines: ['new0', 'new1'], keep: ['table'], keepExistingCount: 1, inheritedBy: [] };
  runKeepTableCommandBody(meta, part);
  assert.equal(state.text, 'original', 'v1 rewrote the reused prefix BEFORE checking AddElement existed -- a real document would end up half-edited; the fix checks every precondition first');
});
