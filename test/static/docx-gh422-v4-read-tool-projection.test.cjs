'use strict';

/**
 * GH #422 v4 (measured gap, found while writing the U4 LIVE harness): S1's own stated goal --
 * "mezok es TOC lathatova tetele a readben" ("making fields and TOC VISIBLE IN THE READ") -- was
 * never actually wired into the READ-TOOL's own projection. v1-v3 added `inline`/`fields` to
 * inventory.cjs's blocks and `toc` to inventory.cjs's document, but `src/server/read-tools.cjs`'s
 * `textOf`/`formatOf`/`DOCX_PROJECTIONS.read_text` never passed either through -- a caller of the
 * PRODUCT `docx_read` tool (read_text/read_formatting) never actually saw a field or a TOC
 * identification, only the internal WRITE-side S3 gate (text.cjs's classify()) ever read them.
 *
 * These tests exercise the REAL `propertyQuery()` driver string (the SAME `run()` helper as
 * docx-gh422-s1-fields-toc-vm.test.cjs) through `normalizeInventory` and then through
 * `DOCX_PROJECTIONS.read_text`/`read_formatting` -- the exact path a real `docx_read` call takes
 * -- proving the field is now in the PRODUCT-FACING projection, not just the internal inventory.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { DOCX_PROJECTIONS, trackChangesContextOf } = require('../../src/server/read-tools.cjs');

const run = (doc, src = propertyQuery()) => {
  const sandbox = { Api: { GetDocument: () => doc }, result: undefined };
  vm.createContext(sandbox);
  return JSON.parse(JSON.stringify(vm.runInContext(`(function(){ ${src} })()`, sandbox)));
};

const para = (text, toJSON) => ({
  GetClassType: () => 'paragraph',
  GetText: () => `${text}\r\n`,
  GetElementsCount: () => 0,
  GetElement: () => null,
  ToJSON: () => toJSON,
});

const SIMPLE_JSON = { type: 'paragraph', content: [{ type: 'run', content: [{ type: 'pgNum' }] }] };
const COMPLEX_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'fldChar' }] },
  { type: 'run', content: [{ type: 'instrText', instr: ' PAGEREF GH397_BOOKMARK \\h' }] },
] };
const PLAIN_JSON = { type: 'paragraph', content: [{ type: 'run' }] };

const throwingPara = (text) => ({
  GetClassType: () => 'paragraph',
  GetText: () => `${text}\r\n`,
  GetElementsCount: () => 0,
  GetElement: () => null,
  ToJSON: () => { throw new Error('boom'); },
});

function baseDoc(paragraphs, contentControls = []) {
  return {
    GetElementsCount: () => paragraphs.length, GetElement: i => paragraphs[i],
    Search: () => [],
    GetAllBookmarksNames: () => [], GetBookmarkRange: () => ({ GetText: () => '' }),
    GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
    GetAllContentControls: () => contentControls,
  };
}

/** builds a real inventory from a real propertyQuery() driver run -- the SAME shape
 * `readOnce()` hands to `f.inventory.normalizeInventory(r.payload)` in read-tools.cjs. */
function inventoryFrom(paragraphs, contentControls) {
  const doc = baseDoc(paragraphs, contentControls);
  const r = run(doc);
  const html = r.paragraphs.map(p => `<p>${p.text}</p>`).join('');
  return normalizeInventory({ html, paragraphs: r.paragraphs, document: r.document });
}

test('read_text PROJECTION now carries inline/fields per paragraph -- the measured gap this card found', () => {
  const inv = inventoryFrom([
    para('Simple page field', SIMPLE_JSON),
    para('Complex pageref field', COMPLEX_JSON),
    para('Plain paragraph', PLAIN_JSON),
  ]);
  const out = DOCX_PROJECTIONS.read_text(inv);
  const byText = t => out.blocks.find(b => b.text === t);
  assert.deepEqual(byText('Simple page field').inline, ['pgNum']);
  assert.deepEqual(byText('Simple page field').fields, [{ kind: 'simple', instr: null, result: null }]);
  assert.deepEqual(byText('Complex pageref field').inline, ['fldChar', 'instrText']);
  assert.deepEqual(byText('Complex pageref field').fields, [{ kind: 'complex', instr: ' PAGEREF GH397_BOOKMARK \\h', result: null }]);
  assert.deepEqual(byText('Plain paragraph').inline, [], 'a field-free paragraph: empty array, never null/absent');
  assert.deepEqual(byText('Plain paragraph').fields, []);
});

test('read_text PROJECTION carries document-level toc identification, never inferred from PAGEREF text', () => {
  const cc = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'Table of Contents' } } }) };
  const inv = inventoryFrom([para('Some PAGEREF _Toc12345 host text', COMPLEX_JSON)], [cc]);
  const out = DOCX_PROJECTIONS.read_text(inv);
  assert.deepEqual(out.toc, { present: true, index: 0, gallery: 'Table of Contents', entryTexts: null });
});

test('read_text PROJECTION toc is null when no content control exposes the docPartObj marker', () => {
  const inv = inventoryFrom([para('Plain paragraph', PLAIN_JSON)], []);
  const out = DOCX_PROJECTIONS.read_text(inv);
  assert.equal(out.toc, null);
});

test('read_formatting PROJECTION now carries inline/fields per block row, the SAME pass-through as read_text', () => {
  const inv = inventoryFrom([para('Simple page field', SIMPLE_JSON), para('Plain paragraph', PLAIN_JSON)]);
  const out = DOCX_PROJECTIONS.read_formatting(inv);
  const row = t => out.units.find(u => u.text === t);
  assert.deepEqual(row('Simple page field').inline, ['pgNum']);
  assert.deepEqual(row('Simple page field').fields, [{ kind: 'simple', instr: null, result: null }]);
  assert.deepEqual(row('Plain paragraph').inline, []);
});

// ec1ddc40 U2 (the card's own DECISION, point 2): the invariant's own CONDITION is now "attachMode
// 'text-match'" (never a provable document-wide position), not "duplicate text" by itself -- split
// into two tests, replacing the single one that used to assert the condition was "duplicate text"
// unconditionally.

test("POSITION-MODE PROVEN: a block with no unique live match, but a document-wide provable position (this helper's own html is built 1:1 from r.paragraphs, so lengths always match here), now attaches via POSITION -- inline/fields are NO LONGER null", () => {
  // two live paragraphs sharing the SAME text -- attachTo()'s own text match is non-unique for
  // both, but inventory.cjs's own attachMode is 'positional' for THIS fixture (inventoryFrom's own
  // html is always length-matched to r.paragraphs, by construction -- see positionalUnits()'s own
  // header comment in inventory.cjs for why that is the ONLY provable case), so each 'Dup' block
  // attaches to its OWN raw paragraph by position, not by the now-ambiguous text match.
  const inv = inventoryFrom([para('Dup', SIMPLE_JSON), para('Dup', SIMPLE_JSON)]);
  assert.equal(inv.attachMode, 'positional');
  assert.equal(inv.attachModeReason, null);
  const out = DOCX_PROJECTIONS.read_text(inv);
  for (const b of out.blocks.filter(x => x.text === 'Dup')) {
    assert.deepEqual(b.inline, ['pgNum']);
    assert.deepEqual(b.fields, [{ kind: 'simple', instr: null, result: null }]);
  }
  assert.equal(out.attachMode, 'positional', 'the mode is visible on the read_text projection itself, not just the internal inventory');
});

test("REGRESSION GUARD: a block with no unique live match AND no provable position (an extra, length-breaking HTML block) still gets inline:null/fields:null through the projection -- the ORIGINAL invariant, now scoped to attachMode:'text-match' rather than to 'duplicate text' unconditionally", () => {
  const doc = baseDoc([para('Dup', SIMPLE_JSON), para('Dup', SIMPLE_JSON)]);
  const r = run(doc);
  // ONE extra HTML block with no corresponding raw paragraph -- breaks positionalUnits().length ===
  // paragraphs.length, the ONLY precondition attachMode:'positional' ever needs (inventory.cjs's
  // own positionalUnits() header comment). inventoryFrom() itself always keeps the two counts
  // equal (its own html is built FROM r.paragraphs), so this test cannot reuse it -- the html is
  // built the SAME way, by hand, plus the one extra block.
  const html = r.paragraphs.map(p => `<p>${p.text}</p>`).join('') + '<p>Extra unmatched block</p>';
  const inv = normalizeInventory({ html, paragraphs: r.paragraphs, document: r.document });
  assert.equal(inv.attachMode, 'text-match');
  assert.equal(inv.attachModeReason, 'length-mismatch');
  const out = DOCX_PROJECTIONS.read_text(inv);
  for (const b of out.blocks.filter(x => x.text === 'Dup')) {
    assert.equal(b.inline, null);
    assert.equal(b.fields, null);
  }
});

// GH #422 v16 (the review's own LIVE finding): a throwing ToJSON still reads inline:['UNREAD']
// (unchanged, REGRESSION 1's own discipline), but now ALSO carries inlineUnreadable, the stage
// and a truncated detail -- through the SAME read_text/read_formatting projection as inline/
// fields/toc above, not just internally in inventory.cjs.
test('read_text/read_formatting PROJECTION carries inlineUnreadable alongside inline:[\'UNREAD\'] for a throwing paragraph, end to end', () => {
  const inv = inventoryFrom([throwingPara('Throwing ToJSON'), para('Plain paragraph', PLAIN_JSON)]);
  const outText = DOCX_PROJECTIONS.read_text(inv);
  const bad = outText.blocks.find(b => b.text === 'Throwing ToJSON');
  assert.deepEqual(bad.inline, ['UNREAD']);
  assert.equal(typeof bad.inlineUnreadable, 'string');
  assert.match(bad.inlineUnreadable, /^TOJSON:/);
  const good = outText.blocks.find(b => b.text === 'Plain paragraph');
  assert.deepEqual(good.inline, []);
  assert.equal(good.inlineUnreadable, null, 'a readable paragraph never carries inlineUnreadable');

  const outFmt = DOCX_PROJECTIONS.read_formatting(inv);
  const badRow = outFmt.units.find(u => u.text === 'Throwing ToJSON');
  assert.deepEqual(badRow.inline, ['UNREAD']);
  assert.match(badRow.inlineUnreadable, /^TOJSON:/);
});

// GH #422 next version (card comment #ref): the SAME end-to-end projection path, for
// fieldSummaryOf's own independent ToJSON() call on the SAME element -- fields: null (never a
// guessed []) and fieldsUnreadable names the stage, through read_text/read_formatting.
test('read_text/read_formatting PROJECTION carries fieldsUnreadable alongside fields:null for a throwing paragraph, end to end', () => {
  const inv = inventoryFrom([throwingPara('Throwing ToJSON'), para('Plain paragraph', PLAIN_JSON)]);
  const outText = DOCX_PROJECTIONS.read_text(inv);
  const bad = outText.blocks.find(b => b.text === 'Throwing ToJSON');
  assert.equal(bad.fields, null);
  assert.equal(typeof bad.fieldsUnreadable, 'string');
  assert.match(bad.fieldsUnreadable, /^TOJSON:/);
  const good = outText.blocks.find(b => b.text === 'Plain paragraph');
  assert.deepEqual(good.fields, []);
  assert.equal(good.fieldsUnreadable, null, 'a readable paragraph never carries fieldsUnreadable');

  const outFmt = DOCX_PROJECTIONS.read_formatting(inv);
  const badRow = outFmt.units.find(u => u.text === 'Throwing ToJSON');
  assert.equal(badRow.fields, null);
  assert.match(badRow.fieldsUnreadable, /^TOJSON:/);
});

test('trackChangesContextOf is unaffected -- the pre-existing read_text machinery this change sits next to', () => {
  const inv = inventoryFrom([para('Plain paragraph', PLAIN_JSON)]);
  const ctx = trackChangesContextOf(inv.document, inv.blocks);
  assert.deepEqual(ctx.textAdd, []);
  assert.deepEqual(ctx.textRem, []);
});
