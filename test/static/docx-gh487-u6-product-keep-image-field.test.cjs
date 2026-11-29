'use strict';

/**
 * GH #487 U6 PRODUCT UNIT (tracker #ref, a maintainer's kiosztás): generalizes U4/U5's own
 * `keep: ['table']` mechanism to `keep: ['image']` and `keep: ['field']` -- a part holding
 * EXACTLY ONE image-only or PAGE-field-only paragraph (zero readable text, `inline[]` matching
 * the kind's own tag set) can be written the SAME way: every OTHER (plain-text) paragraph's own
 * single text run reused in place, insert/delete exactly as U5 already does, the special
 * paragraph structurally SKIPPED by its own ORDINAL (never reused, never deleted, never an
 * insertion target).
 *
 * MECHANISM measured LIVE on this same card (U6's own technique probe, kor1 + kor2 -- maintainer's
 * patch, a maintainer's LIVE run, tracker comments #ref-#ref): a kept image/field paragraph ending the
 * part does NOT trigger the engine's "never end on a table" auto-append (unlike a kept table) --
 * so, unlike keepTableTerminal/targetPartChangesKeepTable, NO "+1 trailing empty" tolerance here.
 * A combination of kinds (`['table','image']` etc.) is explicitly NOT supported this round (see
 * keepDescriptor's own doc comment in header-footer.cjs) -- covered as a regression guard in
 * docx-gh487-u4-product-keep-table-lines.test.cjs (tests 6/6b), not re-duplicated here.
 *
 * These are Node-side unit tests against hand-built fake `part` shapes (the SAME convention
 * docx-gh487-u4-product-keep-table-lines.test.cjs already uses for the table kind) -- they do NOT
 * reach a real DS engine; the LIVE behaviour (no auto-append, AddDrawing/AddPageNumber mechanics)
 * is the technique probe's own, separate, already-measured finding.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const DEFAULTS = Object.freeze({ fontFamily: 'Times New Roman', fontSize: 11 });

function onePartSection(footerDefault, headerDefault = null) {
  return { header: { default: headerDefault, even: null, title: null }, footer: { default: footerDefault, even: null, title: null }, titlePage: false, evenAndOdd: false };
}
function primaryOf(sectionsArr) { return { document: { sections: sectionsArr, defaultText: DEFAULTS } }; }
function planOp(step) { const r = hf.plan(step, 0); assert.ok(r.ok, `plan() should accept this step: ${r.detail}`); return r.operation; }
function planRejected(step) { const r = hf.plan(step, 0); assert.equal(r.ok, false, `plan() should reject this step, got: ${JSON.stringify(r)}`); return r; }
function writeReq(step) { return validateDocxWriteRequest({ fileId: '123', task: { id: 't0', steps: [{ id: 's0', ...step }] } }); }

const RUN_DEFAULTS = Object.freeze({ bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 22, color: 'auto', hasDrawing: false });
const FORMAT = Object.freeze({ bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 11, alignment: 'left', tabs: [] });

const mkText = t => ({ text: t, format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: t }], inline: [] });
// U6's own technique probe, kor2, LIVE-confirmed shapes: an image-only paragraph (AddDrawing) and
// a simple-field-only paragraph (AddPageNumber) both read with ZERO text-bearing runs; the probe's
// own SETUP left one auto-inserted EMPTY run in place either way -- modelled here as a single
// empty-text run, the SAME shape docx-driver.cjs's own textRuns filter (`r.text !== ''`) already
// excludes from any run-count check.
const P_IMAGE = Object.freeze({ text: '', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: '', hasDrawing: true }], inline: ['blipFill'] });
const P_FIELD_SIMPLE = Object.freeze({ text: '', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: '' }], inline: ['pgNum'] });
// a COMPLEX field's own cached-result run DOES carry readable text (the U2a2 card's own measured
// fact, reused verbatim) -- still a valid `keep: ['field']` special paragraph, just a different
// inline shape than the simple one.
const P_FIELD_COMPLEX = Object.freeze({ text: '1', format: FORMAT, runs: ['', '', '', '1', ''].map(t => ({ ...RUN_DEFAULTS, text: t })), inline: ['fldChar', 'instrText'] });

function midImagePart() { return { paragraphs: 3, simple: false, withTables: false, paras: [mkText('before'), P_IMAGE, mkText('after')] }; }
function midFieldPart(kind = 'simple') { return { paragraphs: 3, simple: false, withTables: false, paras: [mkText('before'), kind === 'simple' ? P_FIELD_SIMPLE : P_FIELD_COMPLEX, mkText('after')] }; }

test('1. POZ: image kept mid-part (1 before, image, 1 after) -- plan+classify APPLY, then SATISFIED', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW', 'after NEW'], keep: ['image'] });
  const primary = primaryOf([onePartSection(midImagePart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.deepEqual(c.evidence.keep, ['image']);

  const appliedPart = { ...midImagePart(), paras: [mkText('before NEW'), P_IMAGE, mkText('after NEW')] };
  const c2 = hf.classify(primaryOf([onePartSection(appliedPart)]), op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
  assert.equal(c2.evidence.proof, 'fresh-live-part-paragraphs-hold-the-lines-table-kept');
});

test('2. POZ: simple PAGE field kept mid-part -- APPLY, then SATISFIED', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW', 'after NEW'], keep: ['field'] });
  const c = hf.classify(primaryOf([onePartSection(midFieldPart('simple'))]), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const appliedPart = { ...midFieldPart('simple'), paras: [mkText('before NEW'), P_FIELD_SIMPLE, mkText('after NEW')] };
  const c2 = hf.classify(primaryOf([onePartSection(appliedPart)]), op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
});

test('2b. POZ: complex field (cached-result text) kept mid-part -- APPLY', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW', 'after NEW'], keep: ['field'] });
  const c = hf.classify(primaryOf([onePartSection(midFieldPart('complex'))]), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('3. GH #487 U6, POZ: 2 -> 3 (insert after the kept image, no auto-append tolerance)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW', 'after NEW', 'extra'], keep: ['image'] });
  const c = hf.classify(primaryOf([onePartSection(midImagePart())]), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  // exact match (no trailing-empty tolerance): the applied shape has EXACTLY 4 paragraphs
  const appliedPart = { ...midImagePart(), paragraphs: 4, paras: [mkText('before NEW'), P_IMAGE, mkText('after NEW'), mkText('extra')] };
  const c2 = hf.classify(primaryOf([onePartSection(appliedPart)]), op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
  // a genuinely unexplained extra (the table-only auto-append shape) is REFUSED, never guessed --
  // this is the discriminator against keepTableTerminal's own tolerance.
  const extraEmptyPart = { ...midImagePart(), paragraphs: 4, paras: [mkText('before NEW'), P_IMAGE, mkText('after NEW'), mkText('')] };
  const c3 = hf.classify(primaryOf([onePartSection(extraEmptyPart)]), op);
  assert.notEqual(c3.state, 'SATISFIED', JSON.stringify(c3));
});

test('4. GH #487 U6, POZ: 2 -> 1 (delete \'after\', image stays mid-part, never trailing)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW'], keep: ['image'] });
  const c = hf.classify(primaryOf([onePartSection(midImagePart())]), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const appliedPart = { ...midImagePart(), paragraphs: 2, paras: [mkText('before NEW'), P_IMAGE] };
  const c2 = hf.classify(primaryOf([onePartSection(appliedPart)]), op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));
});

test('5. NEG: zero special paragraphs present but keep: [\'image\'] given -> FAIL_CLOSED, named count:0', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a', 'b'], keep: ['image'] });
  const plainPart = { paragraphs: 2, simple: true, withTables: false, paras: [mkText('a'), mkText('b')] };
  const c = hf.classify(primaryOf([onePartSection(plainPart)]), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-shape-image-count:0');
});

test('6. NEG: TWO image paragraphs present -> FAIL_CLOSED, named count:2 (only exactly one is supported)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a'], keep: ['image'] });
  const twoImagesPart = { paragraphs: 3, simple: false, withTables: false, paras: [P_IMAGE, mkText('a'), P_IMAGE] };
  const c = hf.classify(primaryOf([onePartSection(twoImagesPart)]), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-shape-image-count:2');
});

test('7. NEG: a table ALSO present with keep: [\'image\'] -> FAIL_CLOSED, named table-also-present-unsupported', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a'], keep: ['image'] });
  const part = { paragraphs: 2, simple: false, withTables: true, tables: [{ at: 2, rows: [['x']] }], paras: [mkText('a'), P_IMAGE] };
  const c = hf.classify(primaryOf([onePartSection(part)]), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-keep-shape-image-table-also-present-unsupported');
});

test('8. NEG (REGRESSION GUARD, U2a/U2a2 ordering, generalized): a to-be-DELETED TEXT paragraph that unexpectedly holds a COMPLEX field is refused, named -- the SAME field-safety discipline the table kind already has (FIELD_INLINE_TYPES, reused verbatim; a bare simple-field/pgNum paragraph with no text run of its own is a pre-existing, narrower scope boundary this generalization does not widen -- the table kind\'s own delete-loop has the identical limit)', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW'], keep: ['image'] });
  // 'after' (the one about to be deleted, since lines.length === 1) is a field, not plain text
  const part = { paragraphs: 3, simple: false, withTables: false, paras: [mkText('before'), P_IMAGE, P_FIELD_COMPLEX] };
  const c = hf.classify(primaryOf([onePartSection(part)]), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.match(c.evidence.reason, /delete-has-field/);
});

test('9. NEG: a REUSED text paragraph with more than one text run is refused, named -- same ordering as the table kind', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['x', 'y'], keep: ['field'] });
  const mixedRun = { text: 'ab', format: { ...FORMAT, bold: undefined }, runs: [{ ...RUN_DEFAULTS, text: 'a' }, { ...RUN_DEFAULTS, text: 'b' }], inline: [] };
  const part = { paragraphs: 3, simple: false, withTables: false, paras: [mixedRun, P_FIELD_SIMPLE, mkText('y')] };
  const c = hf.classify(primaryOf([onePartSection(part)]), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.match(c.evidence.reason, /text-runs:0:2/);
});

test('10. plan()-level: keep: [\'image\']/[\'field\'] accepted, each a frozen single-item array', () => {
  const opImg = planOp({ intent: 'edit_header', section: { index: 0, of: 1 }, lines: ['x'], keep: ['image'] });
  assert.deepEqual(opImg.keep, ['image']);
  const opFld = planOp({ intent: 'edit_header', section: { index: 0, of: 1 }, lines: ['x'], keep: ['field'] });
  assert.deepEqual(opFld.keep, ['field']);
});

test('11. the real validateDocxWriteRequest (SCHEMA layer) accepts keep: [\'image\']/[\'field\']', () => {
  assert.equal(writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a'], keep: ['image'] }).ok, true);
  assert.equal(writeReq({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['a'], keep: ['field'] }).ok, true);
});

test('12. GH #487 U6, L3 preservation (verifyPreservation): the kept image paragraph\'s own inline content and run properties unchanged, position shifted by exactly the insert/delete, text paragraphs checked the same way the table kind already is', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW', 'after NEW', 'extra'], keep: ['image'] });
  const beforeFooter = midImagePart();
  const afterFooter = { ...midImagePart(), paragraphs: 4, paras: [mkText('before NEW'), P_IMAGE, mkText('after NEW'), mkText('extra')] };
  const before = { primary: primaryOf([onePartSection(beforeFooter)]) };
  const after = { primary: primaryOf([onePartSection(afterFooter)]) };
  const v = hf.verifyPreservation(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v));
});

test('13. GH #487 U6, L3 NEG: a kept image paragraph whose own inline content changed (e.g. silently became a field) fails preservation, named', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, lines: ['before NEW', 'after NEW'], keep: ['image'] });
  const beforeFooter = midImagePart();
  const afterFooter = { ...midImagePart(), paras: [mkText('before NEW'), P_FIELD_SIMPLE, mkText('after NEW')] };
  const before = { primary: primaryOf([onePartSection(beforeFooter)]) };
  const after = { primary: primaryOf([onePartSection(afterFooter)]) };
  const v = hf.verifyPreservation(op, before, after);
  assert.equal(v.ok, false, JSON.stringify(v));
});
