'use strict';

/**
 * GH #487 U2a2: a maintainer's LIVE run of U2a's own patch (prod /7, deployed d28f8cbb) found the fix
 * SHIPPED BUT INERT -- the real engine's `read_headers_footers` on the EXACT PAGE field that
 * caused the original bug returned `inline: []`, not `['fldChar', 'instrText']`. U2a's tag-based
 * check never fires on this field; ROUND1 of the U1 probe stayed `APPLIED` on the real engine.
 * This is the SAME class of gap GH #481/#485 already found (a driver projection and a family's
 * own test fixture silently diverging) -- here between the driver's `inline[]` tag projection and
 * what this engine's ToJSON tree actually exposes for THIS specific field.
 *
 * The real measured shape (a maintainer's own `ZZ_HF_READ`, copied verbatim below, not re-guessed):
 *   P2 (the PAGE field): inline [], 5 runs ('', '', '', '1', ''), textRunsCount 1
 *   P1 (an image, SAME document): inline ['blipFill','image','paraDrawing'], 1 run (text '')
 *   P3 (mixed bold+italic, SAME document): inline [], 2 runs, BOTH textful
 *   P0 (plain, SAME document): inline [], 1 run, textful
 *
 * The fix: `runShapeSuspectsField` in header-footer.cjs -- when `inline` is a PROVABLY empty array
 * (not unreadable) on a paragraph with more than one run and exactly one of them textful, that
 * run-count shape is itself the field-serialization artifact, refused by name
 * (`header-footer-paragraph-run-shape-suspect-field`), regardless of what `inline[]` says.
 *
 * REGRESSION GUARD (the reason this needed a SECOND round, not a widened first check): a broader
 * "any multi-run, one-textful paragraph" rule would ALSO refuse the LIVE-PROVEN-SAFE "text next to
 * an image" shape (GH #289's own LIVE acceptance round, gh289-docx-hf-paragraph-mode-product.
 * live.cjs: "ROUND 3 paragraph 1 (text next to the image) -> APPLIED") and the "Page <PAGE>"
 * simple-field shape (already guarded against in U2a's own test file) -- BOTH leave `inline`
 * NON-empty (image: 'paraDrawing'; simple field: 'pgNum'), so `runShapeSuspectsField`'s own
 * `inline.length === 0` condition excludes them by construction, not by naming every safe tag.
 *
 * RED (pre-fix) / GREEN (post-fix), confirmed manually (`git stash` the header-footer.cjs hunk):
 * the real-P2-shape test below goes from `APPLY` (the LIVE bug, reproducing a maintainer's own ROUND1
 * finding exactly) to `FAIL_CLOSED`.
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

// ---- a maintainer's OWN measured real paragraph objects (ZZ_HF_READ), copied verbatim -------------------

const RUN_DEFAULTS = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 22, color: 'auto', hasDrawing: false };
const FORMAT = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Times New Roman', fontSize: 11, alignment: 'left', tabs: [] };

const P0_REAL = { text: 'GH381fixture plain paragraph', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture plain paragraph' }], inline: [] };
const P1_REAL = { text: '', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: '', hasDrawing: true }], inline: ['blipFill', 'image', 'paraDrawing'] };
const P2_REAL = { text: '1', format: FORMAT, runs: ['', '', '', '1', ''].map(t => ({ ...RUN_DEFAULTS, text: t })), inline: [] };
const P3_REAL = { text: 'GH381fixture boldGH381fixture italic', format: { ...FORMAT, bold: undefined, italic: undefined }, runs: [{ ...RUN_DEFAULTS, text: 'GH381fixture bold', bold: true }, { ...RUN_DEFAULTS, text: 'GH381fixture italic', italic: true }], inline: [] };

function footerPart() { return { paragraphs: 4, simple: true, tables: [], withTables: false, paras: [P0_REAL, P1_REAL, P2_REAL, P3_REAL] }; }

test('classify, paragraph mode: the REAL measured P2 shape (inline [], 5 runs, textRunsCount 1) is FAIL_CLOSED, named -- reproduces zero\'s own LIVE finding exactly', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 2, of: 4 }, text: 'GH487fixture P2 edit attempt' });
  const primary = primaryOf([onePartSection(footerPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-run-shape-suspect-field');
});

test('NEGATIVE CONTROL (REGRESSION GUARD): the REAL measured P3 shape (mixed bold+italic, inline [] but BOTH runs textful) still refuses via its OWN text-runs:2 reason, not the new run-shape check', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 3, of: 4 }, text: 'ZQ new text' });
  const primary = primaryOf([onePartSection(footerPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-text-runs:2');
});

test('NEGATIVE CONTROL: the REAL measured P0 shape (plain, single run) is UNAFFECTED -- still APPLY', () => {
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 0, of: 4 }, text: 'ZQ new text' });
  const primary = primaryOf([onePartSection(footerPart())]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('NEGATIVE CONTROL (REGRESSION GUARD): "text next to an image" -- a SEPARATE, non-empty literal run beside an image run (LIVE-proven APPLIED, GH #289 acceptance round) must stay APPLY -- inline is NON-empty (paraDrawing), so runShapeSuspectsField does not fire', () => {
  const textRun = { ...RUN_DEFAULTS, text: 'HA plain two' };
  const imageRun = { ...RUN_DEFAULTS, text: '', hasDrawing: true };
  const headerPart = { paragraphs: 2, simple: true, tables: [], withTables: false, paras: [
    { text: 'HA styled one', format: FORMAT, runs: [{ ...RUN_DEFAULTS, text: 'HA styled one' }], inline: [] },
    { text: 'HA plain two', format: FORMAT, runs: [textRun, imageRun], inline: ['paraDrawing'] },
  ] };
  const op = planOp({ intent: 'edit_header', section: { index: 0, of: 1 }, paragraph: { index: 1, of: 2 }, text: 'HA plain two NEW' });
  const primary = primaryOf([onePartSection(null, headerPart)]);
  const c = hf.classify(primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

// ---- end-to-end through the REAL normalizeInventory() -- the exact #481/#485-shaped lesson this
// round itself is about: confirm inline stays `[]` (not renamed/reshaped) through normalization ---

function footerInventory(parasRaw) {
  const raw = { html: '<p>x</p>', paragraphs: [], document: { sections: [{ header: {}, footer: { default: {
    paragraphs: parasRaw.length, simple: true, withTables: false, tables: [], paras: parasRaw,
  } }, titlePage: false, evenAndOdd: false }] } };
  return normalizeInventory(raw);
}

test('end-to-end through normalizeInventory(): the REAL P2 shape still carries an EMPTY inline[] after normalization (no silent reshape hides the gap from the guard OR invents a tag that was never there)', () => {
  const inv = footerInventory([P0_REAL, P1_REAL, P2_REAL, P3_REAL]);
  const normalizedP2 = inv.document.sections[0].footer.default.paras[2];
  assert.deepEqual([...normalizedP2.inline], []);
  assert.equal(normalizedP2.runs.filter(r => r.text !== '').length, 1);
  const op = planOp({ intent: 'edit_footer', section: { index: 0, of: 1 }, paragraph: { index: 2, of: 4 }, text: 'ZQ new text' });
  const c = hf.classify(inv, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'FAIL_CLOSED_UNSUPPORTED_SHAPE:header-footer-paragraph-run-shape-suspect-field');
});
