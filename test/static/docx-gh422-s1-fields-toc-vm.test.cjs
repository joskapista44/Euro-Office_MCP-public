'use strict';

/**
 * GH #422 S1 (offline, vm): the main-body paragraph read gains `inline`/`fields` (the SAME data
 * header/footer paragraphs already carry), and the document gains `toc` (a content control's own
 * ToJSON() exposing a docPartObj/docPartGallery key -- NEVER inferred from a 'PAGEREF _Toc...' text
 * pattern, the card's own explicit U3 prohibition).
 *
 * REGRESSION 1 (the own bug this card hit, 2026-11-10): the first attempt declared PLAIN_PARAGRAPH_
 * TYPES/inlineTypesOf/fieldSummaryOf AFTER the new call site that uses them. `function` declarations
 * are hoisted, but the `const` they close over is not -- a ReferenceError (temporal dead zone),
 * silently caught by inlineTypesOf's own try/catch into ['UNREAD'] for every paragraph. The tests
 * below exercise the REAL propertyQuery() string in a vm against mock paragraphs with distinct
 * simple-field / complex-field / plain / throwing shapes; if the declaration order regresses, the
 * simple/complex cases below fail (they would read ['UNREAD'] instead of their real inline types).
 *
 * REGRESSION 2 (U3 v2, a maintainer's review #ref point 1): the instrText node's instruction text lives
 * on its OWN 'instr' key, not '.Value'/'.Text'/'.text' (v1's guess, confirmed WRONG against a real
 * engine node). v1 also concatenated every instrText node in a paragraph into ONE joined string --
 * TWO DIFFERENT fields in one paragraph (COMPLEX_TWO_FIELDS_JSON below, the TOC's own measured
 * shape: a PAGEREF entry next to another field) silently merged into one entry instead of two.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory, tocEntryHeadingText } = require('../../src/adapters/docx/inventory.cjs');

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

const throwingPara = (text) => ({
  GetClassType: () => 'paragraph',
  GetText: () => `${text}\r\n`,
  GetElementsCount: () => 0,
  GetElement: () => null,
  ToJSON: () => { throw new Error('boom'); },
});

const SIMPLE_JSON = { type: 'paragraph', content: [{ type: 'run', content: [{ type: 'pgNum' }] }] };
// the REAL engine node shape (a maintainer's U3 review #ref, point 1, quoted from the card's own prod
// rc-run output): {"type":"instrText","instr":"DATE \\* MERGEFORMAT"} -- 'instr', never '.Value'.
const COMPLEX_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'fldChar' }] },
  { type: 'run', content: [{ type: 'instrText', instr: ' PAGEREF GH397_BOOKMARK \\h' }] },
] };
// two SEPARATE complex fields in one paragraph (the TOC's own measured shape: a PAGEREF entry
// sits next to another field) -- v1's join('') would have merged these into one string.
const COMPLEX_TWO_FIELDS_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'fldChar' }] },
  { type: 'run', content: [{ type: 'instrText', instr: ' PAGEREF _Toc1 \\h' }] },
  { type: 'run', content: [{ type: 'fldChar' }] },
  { type: 'run', content: [{ type: 'instrText', instr: ' DATE \\* MERGEFORMAT' }] },
] };
const PLAIN_JSON = { type: 'paragraph', content: [{ type: 'run' }] };

function baseDoc(paragraphs, contentControls = []) {
  return {
    GetElementsCount: () => paragraphs.length, GetElement: i => paragraphs[i],
    Search: () => [],
    GetAllBookmarksNames: () => [], GetBookmarkRange: () => ({ GetText: () => '' }),
    GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
    GetAllContentControls: () => contentControls,
  };
}
const entry = (r, text) => r.paragraphs.find(p => p.text === text);

// ---- driver: inline / fields (S1) ---------------------------------------------------------------

test('vm: a SIMPLE field (pgNum inline type) is named, NO GetClassType guess -- {kind:"simple", instr:null, result:null}', () => {
  const doc = baseDoc([para('Simple page field', SIMPLE_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  const e = entry(r, 'Simple page field');
  assert.deepEqual(e.inline, ['pgNum']);
  assert.deepEqual(e.fields, [{ kind: 'simple', instr: null, result: null }]);
});

test('vm: a COMPLEX field (fldChar+instrText) reads its instruction text from the instrText node\'s own .instr -- {kind:"complex", instr, result:null}', () => {
  const doc = baseDoc([para('Complex pageref field', COMPLEX_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  const e = entry(r, 'Complex pageref field');
  assert.deepEqual(e.inline.sort(), ['fldChar', 'instrText']);
  assert.deepEqual(e.fields, [{ kind: 'complex', instr: ' PAGEREF GH397_BOOKMARK \\h', result: null }]);
});

test('vm: TWO SEPARATE complex fields in one paragraph are TWO entries, never concatenated into one string (REGRESSION 2)', () => {
  const doc = baseDoc([para('TOC entry with two fields', COMPLEX_TWO_FIELDS_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  const e = entry(r, 'TOC entry with two fields');
  assert.deepEqual(e.fields, [
    { kind: 'complex', instr: ' PAGEREF _Toc1 \\h', result: null },
    { kind: 'complex', instr: ' DATE \\* MERGEFORMAT', result: null },
  ]);
});

test('vm: a plain paragraph has empty inline/fields arrays -- never null, never UNREAD', () => {
  const doc = baseDoc([para('Plain paragraph', PLAIN_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  const e = entry(r, 'Plain paragraph');
  assert.deepEqual(e.inline, []);
  assert.deepEqual(e.fields, []);
});

// GH #422 next version (the card's own LARGE-run LIVE finding, card comment #ref: the SAME
// paragraph whose ToJSON() throws for inlineTypesOf's own call ALSO feeds fieldSummaryOf's own,
// SEPARATE ToJSON() call on the SAME element -- the OLD behaviour silently returned fields: [],
// indistinguishable from "this paragraph genuinely has no fields". Fixed: fields is null (never
// a guessed empty array) and fieldsUnreadable names which stage failed, the SAME discipline
// inlineUnreadable already follows for inline.
test('vm: a throwing ToJSON names itself UNREAD for inline, and null+fieldsUnreadable for fields -- never a guessed empty array', () => {
  const doc = baseDoc([throwingPara('Throwing ToJSON')]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  const e = entry(r, 'Throwing ToJSON');
  assert.deepEqual(e.inline, ['UNREAD']);
  assert.equal(e.inlineUnreadable.split(':')[0], 'TOJSON');
  assert.equal(e.fields, null);
  assert.equal(e.fieldsUnreadable.split(':')[0], 'TOJSON');
});

// GH #422 v16 (the review's own LIVE finding on a large doc with a footnote-reference paragraph:
// the SAME paragraph shape read ['footnoteRef'] on a normal doc and ['UNREAD'] on the large one --
// size- or state-dependent, cause unknown; the review's own ask: name WHICH step failed, not just
// that one did). inlineTypesOf's return value stays byte-identical (['UNREAD']) in all three
// cases; inlineUnreadable is the new, additive, ADJACENT field that names the stage + a truncated
// detail -- never a substitute for inline itself.
const parseFailingPara = (text) => ({
  GetClassType: () => 'paragraph',
  GetText: () => `${text}\r\n`,
  GetElementsCount: () => 0,
  GetElement: () => null,
  ToJSON: () => '{not valid json', // a STRING result (as a real engine ToJSON(false,false) can return) that JSON.parse rejects
});
const walkFailingPara = (text) => ({
  GetClassType: () => 'paragraph',
  GetText: () => `${text}\r\n`,
  GetElementsCount: () => 0,
  GetElement: () => null,
  ToJSON: () => ({ type: 'paragraph', get poison() { throw new Error('walk-boom'); } }),
});

test('vm: inlineUnreadable names WHICH stage failed -- ToJSON itself throwing', () => {
  const doc = baseDoc([throwingPara('Throwing ToJSON')]);
  const e = entry(run(doc), 'Throwing ToJSON');
  assert.deepEqual(e.inline, ['UNREAD']);
  assert.equal(e.inlineUnreadable, 'TOJSON:boom');
});

test('vm: inlineUnreadable names WHICH stage failed -- JSON.parse rejecting a string ToJSON result', () => {
  const doc = baseDoc([parseFailingPara('Unparsable ToJSON')]);
  const e = entry(run(doc), 'Unparsable ToJSON');
  assert.deepEqual(e.inline, ['UNREAD']);
  assert.equal(typeof e.inlineUnreadable, 'string');
  assert.match(e.inlineUnreadable, /^PARSE:/);
});

test('vm: inlineUnreadable names WHICH stage failed -- the walk itself throwing on a poisoned getter', () => {
  const doc = baseDoc([walkFailingPara('Poisoned walk')]);
  const e = entry(run(doc), 'Poisoned walk');
  assert.deepEqual(e.inline, ['UNREAD']);
  assert.equal(e.inlineUnreadable, 'WALK:walk-boom');
});

test('vm: a readable paragraph NEVER carries inlineUnreadable (absent, not null/empty)', () => {
  const doc = baseDoc([para('Plain paragraph', PLAIN_JSON)]);
  const e = entry(run(doc), 'Plain paragraph');
  assert.deepEqual(e.inline, []);
  assert.equal(e.inlineUnreadable, undefined);
});

// GH #422 next version (card comment #ref): the SAME three stages, for fieldSummaryOf's own
// independent ToJSON()/parse/walk of the SAME element -- fields: null (never a guessed []) and
// fieldsUnreadable names which stage failed, mirroring inlineUnreadable's own three tests above.
test('vm: fieldsUnreadable names WHICH stage failed -- ToJSON itself throwing', () => {
  const doc = baseDoc([throwingPara('Throwing ToJSON 2')]);
  const e = entry(run(doc), 'Throwing ToJSON 2');
  assert.equal(e.fields, null);
  assert.equal(e.fieldsUnreadable, 'TOJSON:boom');
});

test('vm: fieldsUnreadable names WHICH stage failed -- JSON.parse rejecting a string ToJSON result', () => {
  const doc = baseDoc([parseFailingPara('Unparsable ToJSON 2')]);
  const e = entry(run(doc), 'Unparsable ToJSON 2');
  assert.equal(e.fields, null);
  assert.equal(typeof e.fieldsUnreadable, 'string');
  assert.match(e.fieldsUnreadable, /^PARSE:/);
});

test('vm: fieldsUnreadable names WHICH stage failed -- the walk itself throwing on a poisoned getter', () => {
  const doc = baseDoc([walkFailingPara('Poisoned walk 2')]);
  const e = entry(run(doc), 'Poisoned walk 2');
  assert.equal(e.fields, null);
  assert.equal(e.fieldsUnreadable, 'WALK:walk-boom');
});

test('vm: a readable paragraph NEVER carries fieldsUnreadable (absent, not null), and a genuinely field-free paragraph keeps fields as an empty array, not null', () => {
  const doc = baseDoc([para('Plain paragraph 2', PLAIN_JSON)]);
  const e = entry(run(doc), 'Plain paragraph 2');
  assert.deepEqual(e.fields, []);
  assert.equal(e.fieldsUnreadable, undefined);
});

test('vm: OTHER paragraphs stay readable when ONE throws (per-element guard, pre-existing discipline extended to fields)', () => {
  const doc = baseDoc([para('P1', SIMPLE_JSON), throwingPara('P2'), para('P3', PLAIN_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'P1').inline, ['pgNum']);
  assert.deepEqual(entry(r, 'P2').inline, ['UNREAD']);
  assert.deepEqual(entry(r, 'P3').inline, []);
});

// GH #422 v13 (the review decision's own LIVE ToJSON path measurement, tracker comment #ref): a
// paragraph's own pPr key carries pPr.sectPr; when that section has a header/footer, sectPr's own
// subtree embeds the HEADER/FOOTER's full content ('hdr'/'docContent' types, and enough depth to
// trip TOO_DEEP) -- none of it is this paragraph's OWN inline content. The fix never descends
// into pPr, surfacing at most the sectPr's own type.
const SECTPR_PLAIN_JSON = { type: 'paragraph', pPr: { type: 'paraPr', sectPr: { type: 'nextPage' } }, content: [{ type: 'run' }] };
// the SAME paragraph, but this section's sectPr ALSO carries the header's own nested content --
// the measured shape from tracker comment #ref, reduced to just the types that matter here.
const SECTPR_WITH_HEADER_JSON = { type: 'paragraph', pPr: { type: 'paraPr', sectPr: { type: 'nextPage',
  headerRef: { type: 'hdr', body: { type: 'docContent', content: [{ type: 'paragraph', content: [{ type: 'run' }] }] } } } }, content: [{ type: 'run' }] };

test('vm: a paragraph with a plain pPr.sectPr reads inline as just the sectPr\'s own type', () => {
  const doc = baseDoc([para('Section plain', SECTPR_PLAIN_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'Section plain').inline, ['nextPage']);
});

test('vm: a header/footer\'s own content reachable through pPr.sectPr never leaks into inline -- SAME result as the header-less paragraph (GH #422 v13, the v11 LIVE regression\'s root cause)', () => {
  const doc = baseDoc([para('Section with header', SECTPR_WITH_HEADER_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'Section with header').inline, ['nextPage'], 'no "hdr", no "docContent", no "TOO_DEEP" -- pPr is never descended into');
});

// a footnote/endnote REFERENCE is a marker in THIS paragraph; the content it points at belongs to
// the note's OWN paragraph (a different part of the document), never this one's.
const FOOTNOTE_REF_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'footnoteRef', content: [{ type: 'footnoteNum' }, { type: 'paragraph', content: [{ type: 'run' }] }] }] },
] };

test('vm: a footnoteRef is named, but the referenced note\'s own content (footnoteNum) never leaks into this paragraph\'s inline', () => {
  const doc = baseDoc([para('Footnote host', FOOTNOTE_REF_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'Footnote host').inline, ['footnoteRef']);
});

// GH #422 v14 (the review decision's own LIVE finding, a real run on prod): FOOTNOTE_REF_JSON above
// nests the note's content UNDER the footnoteRef node itself -- REFERENCE_ONLY_TYPES already stops
// descent there. The REAL shape is different: the note's own content sits on a SIBLING key of the
// footnoteRef's own parent run ('footnotes' for a footnote, 'endnotes' for an endnote per the
// measured path), reachable WITHOUT ever descending into the footnoteRef node. Built verbatim from
// the review decision's own transcribed path dump (content/[1]/footnotes/[0] :: endnote, then
// .../content/[1] :: blockLvlSdt/hdr/docContent/footnoteNum/sectPr nested arbitrarily deep inside
// the note object) -- reduced to just the types that matter here, same convention as SECTPR_WITH_
// HEADER_JSON above.
const NOTE_SIBLING_KEY_PLAIN_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'footnoteRef' }], footnotes: [{ type: 'footnote', content: [{ type: 'paragraph', content: [{ type: 'run' }] }] }] },
] };
const NOTE_SIBLING_KEY_RICH_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'footnoteRef' }], footnotes: [{ type: 'footnote', content: [
    { type: 'paragraph', content: [{ type: 'run', content: [{ type: 'footnoteNum' }] }] },
    { type: 'blockLvlSdt', sdtContent: { type: 'docContent', content: [{ type: 'paragraph', content: [{ type: 'run' }] }] } },
  ], sectPr: { type: 'nextPage', headerReference: { default: { type: 'hdr', content: { type: 'docContent' } } } } }] },
] };
const ENDNOTE_SIBLING_KEY_RICH_JSON = { type: 'paragraph', content: [
  { type: 'run', content: [{ type: 'endnoteRef' }], endnotes: [{ type: 'endnote', content: [
    { type: 'paragraph', content: [{ type: 'run', content: [{ type: 'footnoteNum' }] }] },
    { type: 'blockLvlSdt', sdtContent: { type: 'docContent', content: [{ type: 'paragraph', content: [{ type: 'run' }] }] } },
  ], sectPr: { type: 'nextPage' } }] },
] };

test('vm: a note\'s own content on the run\'s sibling "footnotes" key (not nested under the footnoteRef node) does not leak -- plain note, inline is just footnoteRef', () => {
  const doc = baseDoc([para('Note sibling plain', NOTE_SIBLING_KEY_PLAIN_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'Note sibling plain').inline, ['footnoteRef']);
});

test('vm: the SAME paragraph with a hdr/docContent/blockLvlSdt/sectPr-enriched note gives the SAME inline (GH #422 v14, the real LIVE regression) -- no "hdr", no "docContent", no "blockLvlSdt", no "footnoteNum", no "endnote", no "nextPage", no TOO_DEEP', () => {
  const doc = baseDoc([para('Note sibling rich', NOTE_SIBLING_KEY_RICH_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'Note sibling rich').inline, ['footnoteRef'], 'identical to the plain-note case above -- footnotes is never descended into, with or without content');
});

test('vm: the SAME leak, symmetric for an endnoteRef + its own "endnotes" sibling key', () => {
  const doc = baseDoc([para('Note sibling rich endnote', ENDNOTE_SIBLING_KEY_RICH_JSON)]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'Note sibling rich endnote').inline, ['endnoteRef']);
});

// ---- driver: TOC detection (S1) -------------------------------------------------------------------

test('vm: document.toc names a content control whose own ToJSON() exposes docPartGallery', () => {
  const cc = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'Table of Contents' } } }) };
  const doc = baseDoc([para('H1', PLAIN_JSON)], [cc]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(r.document.toc, { present: true, index: 0, gallery: 'Table of Contents', entryTexts: null });
});

test('vm: document.toc names a control carrying only docPartObj (no gallery string) with gallery:null', () => {
  const cc = { ToJSON: () => ({ sdtPr: { docPartObj: {} } }) };
  const doc = baseDoc([], [cc]);
  const r = run(doc);
  assert.deepEqual(r.document.toc, { present: true, index: 0, gallery: null, entryTexts: null });
});

test('vm: document.toc carries entryTexts read through GetContent() -> paragraph-element walk, when the control exposes it', () => {
  const entryPara = text => ({ GetClassType: () => 'paragraph', GetText: () => text });
  const cc = {
    ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'TOC' } } }),
    GetContent: () => ({
      GetElementsCount: () => 2,
      GetElement: i => [entryPara('Heading One\t1'), entryPara('Heading Two\t2')][i],
    }),
  };
  const doc = baseDoc([], [cc]);
  const r = run(doc);
  assert.deepEqual(r.document.toc, { present: true, index: 0, gallery: 'TOC', entryTexts: ['Heading One\t1', 'Heading Two\t2'] });
});

test('vm: document.toc entryTexts stays null (never []) when GetContent() is absent or throws', () => {
  const ccNoGetContent = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'TOC' } } }) };
  const r1 = run(baseDoc([], [ccNoGetContent]));
  assert.equal(r1.document.toc.entryTexts, null);
  const ccThrows = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'TOC' } } }), GetContent: () => { throw new Error('boom'); } };
  const r2 = run(baseDoc([], [ccThrows]));
  assert.equal(r2.document.toc.entryTexts, null);
});

test('vm: document.toc is null (NEM-MERT) when NO content control exposes the marker -- never inferred from PAGEREF text', () => {
  const cc = { ToJSON: () => ({ sdtPr: { tag: '', alias: '' } }) }; // a maintainer's own U2a measured shape: empty tag/alias
  const doc = baseDoc([para('P_PAGEREF_HOST: PAGEREF _Toc12345 \\h', COMPLEX_JSON)], [cc]);
  const r = run(doc);
  assert.equal(r.document.toc, null, 'a hand-typed-looking PAGEREF _Toc text must NEVER make toc non-null');
});

test('vm: document.toc is null when there are no content controls at all, or the getter is absent', () => {
  assert.equal(run(baseDoc([], [])).document.toc, null);
  const doc = baseDoc([]);
  delete doc.GetAllContentControls;
  assert.equal(run(doc).document.toc, null);
});

test('vm: document.toc skips a control whose ToJSON throws and still finds the marker on a LATER control', () => {
  const bad = { ToJSON: () => { throw new Error('boom'); } };
  const good = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'TOC' } } }) };
  const doc = baseDoc([], [bad, good]);
  const r = run(doc);
  assert.deepEqual(r.document.toc, { present: true, index: 1, gallery: 'TOC', entryTexts: null });
});

// ---- inventory.cjs: attachProperties passthrough --------------------------------------------------

test('inventory: inline/fields attach onto the matching block, null when no unique live match', () => {
  const mk = (inline, fields) => normalizeInventory({
    html: '<p>x</p>',
    paragraphs: [{ text: 'x', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline, fields }],
    document: {},
  });
  const node = inv => inv.blocks.find(b => b.text === 'x') || inv.blocks[0];
  assert.deepEqual(node(mk(['pgNum'], [{ kind: 'simple', instr: null, result: null }])).inline, ['pgNum']);
  assert.deepEqual(node(mk(['pgNum'], [{ kind: 'simple', instr: null, result: null }])).fields, [{ kind: 'simple', instr: null, result: null }]);
  assert.deepEqual(node(mk([], [])).inline, []);
  assert.equal(node(mk(undefined, undefined)).inline, null);
  assert.equal(node(mk(undefined, undefined)).fields, null);
});

test('inventory: document.toc normalizes through tocOf -- a malformed shape becomes null, never thrown', () => {
  const mk = tocField => normalizeInventory({ html: '<p>x</p>', paragraphs: [{ text: 'x' }], document: { toc: tocField } });
  assert.deepEqual(mk({ present: true, index: 2, gallery: 'TOC' }).document.toc, { present: true, index: 2, gallery: 'TOC', entryTexts: null });
  assert.equal(mk(null).document.toc, null);
  assert.equal(mk({ present: false }).document.toc, null, 'present:false is not the shape -- null, not thrown');
  assert.equal(mk('garbage').document.toc, null);
  assert.equal(mk(undefined).document.toc, undefined, 'genuinely not attempted stays undefined, same discipline as trackChangesOf');
});

// ---- inventory.cjs: per-block `toc` structural marker (GH #422 v8, #ref) ------------------------
// Built once in normalizeInventory, by EXACT text equality against document.toc.entryTexts, never
// substring -- v7's own family-level L1(b) used a substring match that ALSO classified the source
// heading as "inside the TOC" (an entry's text is "<heading><tab><page number>", so the heading
// text is always a prefix of its own entry). This marker exists so table-of-contents.cjs's
// verifyPrimitive can tell the two apart.

test('inventory: block.toc is true on the TOC entry paragraph itself (exact match against entryTexts)', () => {
  const html = '<h1>Heading One</h1><p>Heading One\t1</p><p>A body paragraph.</p>';
  const r = normalizeInventory({ html, document: { toc: { present: true, index: 1, gallery: 'TOC', entryTexts: ['Heading One\t1'] } } });
  const entry = r.blocks.find(b => b.text === 'Heading One\t1');
  assert.ok(entry, 'the entry block must be found');
  assert.equal(entry.toc, true);
});

test('inventory: block.toc is false on the source HEADING block, even though its text is a prefix of the entry -- the exact v7 gap', () => {
  const html = '<h1>Heading One</h1><p>Heading One\t1</p><p>A body paragraph.</p>';
  const r = normalizeInventory({ html, document: { toc: { present: true, index: 1, gallery: 'TOC', entryTexts: ['Heading One\t1'] } } });
  const heading = r.blocks.find(b => b.kind === 'heading');
  assert.equal(heading.text, 'Heading One');
  assert.equal(heading.toc, false, 'the heading is NOT the entry -- substring match would have gotten this wrong');
});

test('inventory: block.toc is false on an unrelated body paragraph', () => {
  const html = '<h1>Heading One</h1><p>Heading One\t1</p><p>A body paragraph.</p>';
  const r = normalizeInventory({ html, document: { toc: { present: true, index: 1, gallery: 'TOC', entryTexts: ['Heading One\t1'] } } });
  const body = r.blocks.find(b => b.text === 'A body paragraph.');
  assert.equal(body.toc, false);
});

test('inventory: block.toc is null (unknown, never a guessed false) when entryTexts itself is unread', () => {
  const html = '<h1>Heading One</h1><p>Heading One\t1</p>';
  const r = normalizeInventory({ html, document: { toc: { present: true, index: 1, gallery: 'TOC' } } }); // entryTexts absent -> null
  for (const b of r.blocks) assert.equal(b.toc, null);
});

test('inventory: block.toc is null on every block when document.toc itself is absent/null', () => {
  const html = '<h1>Heading One</h1><p>A body paragraph.</p>';
  assert.ok(normalizeInventory({ html, document: {} }).blocks.every(b => b.toc === null));
  assert.ok(normalizeInventory({ html, document: { toc: null } }).blocks.every(b => b.toc === null));
});

// ---- inventory.cjs: tocEntryHeadingText (GH #422 v9, a maintainer's own LIVE DIAG2 measurement) ----------
// The exact four entryTexts lines a maintainer's LIVE run measured (tracker comment, EARLIER_SESSION
// round), copied VERBATIM -- never retyped, so a hand-fixed whitespace slip can't hide a real
// mismatch. Real OOXML line endings (CRLF), a real trailing tab + page number, and the TOC's own
// trailing blank entry.
const LIVE_ENTRY_TEXTS = [
  'GH422 DIAG2 renamed heading (earlier session)\t1\r\n',
  'GH397 Heading Two (bookmark target)\t1\r\n',
  'GH397 Heading Three\t1\r\n',
  '\r\n',
];

test('tocEntryHeadingText: strips the trailing CRLF and the tab-and-page-number, on the real LIVE entries verbatim', () => {
  assert.equal(tocEntryHeadingText(LIVE_ENTRY_TEXTS[0]), 'GH422 DIAG2 renamed heading (earlier session)');
  assert.equal(tocEntryHeadingText(LIVE_ENTRY_TEXTS[1]), 'GH397 Heading Two (bookmark target)');
  assert.equal(tocEntryHeadingText(LIVE_ENTRY_TEXTS[2]), 'GH397 Heading Three');
});

test('tocEntryHeadingText: the TOC\'s own trailing blank entry reduces to null, never an empty-string "match"', () => {
  assert.equal(tocEntryHeadingText(LIVE_ENTRY_TEXTS[3]), null);
  assert.equal(tocEntryHeadingText(''), null);
  assert.equal(tocEntryHeadingText('\r\n'), null);
});

test('tocEntryHeadingText: NEG -- a heading that is merely a PREFIX of a real entry\'s heading text does not equal it', () => {
  // the exact risk a substring match (v8-and-earlier) would have hidden: "GH397 Heading Two" is a
  // real prefix of LIVE_ENTRY_TEXTS[1]'s own reduced heading text, but it is a DIFFERENT heading.
  assert.notEqual(tocEntryHeadingText(LIVE_ENTRY_TEXTS[1]), 'GH397 Heading Two');
});

test('tocEntryHeadingText: an entry with no tab at all returns its own text unchanged (never assumed -- defensive, not a real-document shape)', () => {
  assert.equal(tocEntryHeadingText('No tab in this one'), 'No tab in this one');
});

test('tocEntryHeadingText: only the LAST tab is the split point -- a heading that itself contains a tab is not truncated early', () => {
  assert.equal(tocEntryHeadingText('Heading\twith\ta\ttab\t1\r\n'), 'Heading\twith\ta\ttab');
});

test('inventory: block.toc on the REAL LIVE entry shape -- a page-number-only change between before/after still identifies the SAME entry as TOC-owned', () => {
  const mk = (headingText, entry) => normalizeInventory({ html: `<h1>${headingText}</h1><p>${entry.replace(/\r\n$/, '')}</p>`, document: { toc: { present: true, index: 0, gallery: 'TOC', entryTexts: [entry] } } });
  const before = mk('GH422 DIAG2 renamed heading (earlier session)', 'GH422 DIAG2 renamed heading (earlier session)\t1\r\n');
  const after = mk('GH422 DIAG2 renamed heading (earlier session)', 'GH422 DIAG2 renamed heading (earlier session)\t2\r\n'); // page number alone changed
  const entryBlockOf = inv => inv.blocks.find(b => b.kind === 'paragraph');
  assert.equal(entryBlockOf(before).toc, true, 'before: the entry paragraph is TOC-owned');
  assert.equal(entryBlockOf(after).toc, true, 'after: still TOC-owned despite the page-number-only change');
  const headingBlockOf = inv => inv.blocks.find(b => b.kind === 'heading');
  assert.equal(headingBlockOf(before).toc, false, 'the heading itself is never TOC-owned, structurally');
  assert.equal(headingBlockOf(after).toc, false);
});

// ---- GH #422 v17 (the review decision's own U-K3 code-reading finding): the throw
// e.ToJSON(false,false) itself produces is atomic for the WHOLE paragraph --
// inlineTypesOf's own walk() never runs (it only ever traverses an ALREADY-parsed JSON object, no
// further engine calls), so there is no per-nested-element point inside walk() to harden against
// a null-Id throw. The fix is at the CALL SITE instead: when the heavy path fails specifically at
// the TOJSON stage, fall back to the ALREADY-independently-measured light path (noteRefs, from
// GetTextPr/GetStyle/GetName, no ToJSON involved) to recover the footnote/endnote-reference marker
// a card U-K2 v2 probe measured clean on the SAME paragraph shape before AND after a rewrite
// elsewhere in the document.

/** A paragraph with ONE run styled 'footnote reference' (or 'endnote reference'), and a
 * controllable ToJSON (throw or succeed) on the paragraph itself -- the run's own ToJSON is never
 * called by the light path, only GetTextPr/GetStyle/GetName. */
function noteRefPara(text, styleName, toJSONBehavior) {
  const run = {
    GetClassType: () => 'run',
    GetTextPr: () => ({ GetStyle: () => ({ GetName: () => styleName }) }),
  };
  return {
    GetClassType: () => 'paragraph',
    GetText: () => `${text}\r\n`,
    GetElementsCount: () => 1,
    GetElement: () => run,
    ToJSON: () => { if (toJSONBehavior instanceof Error) throw toJSONBehavior; return toJSONBehavior; },
  };
}

test('vm RED/GREEN anchor: a footnote-reference paragraph whose ToJSON SUCCEEDS reads the real type -- no fallback needed, confirming the healthy case this fix must not disturb', () => {
  const doc = baseDoc([noteRefPara('Healthy footnote para', 'footnote reference', { type: 'paragraph', content: [{ type: 'run', content: [{ type: 'footnoteRef' }] }] })]);
  const e = entry(run(doc), 'Healthy footnote para');
  assert.deepEqual(e.inline, ['footnoteRef']);
  assert.equal(e.inlineUnreadable, undefined);
});

test('GREEN: a footnote-reference paragraph whose ToJSON THROWS falls back to the light-path marker (footnoteRef), not a bare UNREAD -- inlineUnreadable still names the degraded heavy path', () => {
  const doc = baseDoc([noteRefPara('Throwing footnote para', 'footnote reference', new Error("Cannot read properties of null (reading 'Id')"))]);
  const e = entry(run(doc), 'Throwing footnote para');
  assert.deepEqual(e.inline, ['footnoteRef'], 'the fallback recovers the marker the light path independently confirmed');
  assert.equal(e.inlineUnreadable, "TOJSON:Cannot read properties of null (reading 'Id')", 'the degradation is still named, not hidden');
});

test('GREEN: the SAME fallback for an endnote-reference paragraph whose ToJSON throws', () => {
  const doc = baseDoc([noteRefPara('Throwing endnote para', 'endnote reference', new Error('boom'))]);
  const e = entry(run(doc), 'Throwing endnote para');
  assert.deepEqual(e.inline, ['endnoteRef']);
  assert.equal(e.inlineUnreadable, 'TOJSON:boom');
});

test('RED CONTROL: a plain (non-note-reference) paragraph whose ToJSON throws still reads bare UNREAD -- the fallback never fabricates a marker the light path did not independently confirm', () => {
  const doc = baseDoc([throwingPara('Plain throwing para, no note ref')]);
  const e = entry(run(doc), 'Plain throwing para, no note ref');
  assert.deepEqual(e.inline, ['UNREAD'], 'no noteRefs signal exists for this paragraph, so no fallback marker is invented');
  assert.equal(e.inlineUnreadable.split(':')[0], 'TOJSON');
});

test('RED CONTROL: a PARSE-stage or WALK-stage failure on a footnote-reference paragraph is NOT given the fallback -- only the TOJSON stage is (the engine never produced a result at all; a PARSE/WALK failure means it DID, and silently substituting a different value there would hide a genuinely different defect class)', () => {
  const parseFailingNoteRefPara = (text, styleName) => { const p = noteRefPara(text, styleName, '{not valid json'); return p; };
  const walkFailingNoteRefPara = (text, styleName) => { const p = noteRefPara(text, styleName, { type: 'paragraph', get poison() { throw new Error('walk-boom'); } }); return p; };
  const doc1 = baseDoc([parseFailingNoteRefPara('Parse-fail footnote para', 'footnote reference')]);
  const e1 = entry(run(doc1), 'Parse-fail footnote para');
  assert.deepEqual(e1.inline, ['UNREAD'], 'PARSE stage: no fallback');
  assert.match(e1.inlineUnreadable, /^PARSE:/);
  const doc2 = baseDoc([walkFailingNoteRefPara('Walk-fail footnote para', 'footnote reference')]);
  const e2 = entry(run(doc2), 'Walk-fail footnote para');
  assert.deepEqual(e2.inline, ['UNREAD'], 'WALK stage: no fallback');
  assert.equal(e2.inlineUnreadable, 'WALK:walk-boom');
});

test('GREEN: OTHER paragraphs in the SAME document are unaffected by one paragraph needing the fallback (per-element guard, pre-existing discipline extended again)', () => {
  const doc = baseDoc([
    para('P1 plain', PLAIN_JSON),
    noteRefPara('P2 footnote throws', 'footnote reference', new Error('boom')),
    para('P3 plain', SIMPLE_JSON),
  ]);
  const r = run(doc);
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'P1 plain').inline, []);
  assert.deepEqual(entry(r, 'P2 footnote throws').inline, ['footnoteRef']);
  assert.deepEqual(entry(r, 'P3 plain').inline, ['pgNum']);
});
