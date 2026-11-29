'use strict';

/**
 * GH #508 (word /19, build-rev19.py): two Bridge handlers -- eoListMembers() (serves
 * docx.numbering.listMembers.read/v1 AND is the first step of docx.numbering.listDetach.write/v1's own target
 * resolution) and the SEPARATE inline search in docx.paragraph.numbering.remove/v1 -- both identified a target
 * paragraph with `doc.Search(text).filter(r => r.GetText() === text)`: a RANGE match, so a text that is a PREFIX
 * of another paragraph's text (e.g. "Item 1" is a prefix of "Item 10", "2" of "2.1") produces a SECOND range
 * whose own text equals the shorter target, making an unambiguous paragraph look target-ambiguous. Fixed the
 * SAME way docx-driver.cjs's own GH #506 commit (ref) already fixed the client-side list-members
 * OBSERVATION path: match the hit's OWN PARAGRAPH's full text (trailing line break stripped) against the
 * target, deduplicated per paragraph.
 *
 * This file holds the fix's CONTRACT, run in a vm against fake DS objects that model exactly the shape
 * doc.Search() returns (an array of RANGE objects, each with its own GetText()/GetParagraph(0)) -- never the
 * paragraph array directly, so a false green here could not come from skipping the range indirection.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1');
const V18 = fs.readFileSync(path.join(DIR, 'rev18-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');
const V19 = fs.readFileSync(path.join(DIR, 'rev19-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

const LISTMEMBERS_CAP = 'docx.numbering.listMembers.read/v1';
const REMOVE_CAP = 'docx.paragraph.numbering.remove/v1';

/** the index of the `}` closing the `{` at `open`; strings and escapes skipped */
function closingBrace(src, open) {
  let depth = 0; let quote = null;
  for (let k = open; k < src.length; k += 1) {
    const c = src[k];
    if (quote) { if (c === '\\') k += 1; else if (c === quote) quote = null; continue; }
    if (c === '"' || c === '\'' || c === '`') quote = c;
    else if (c === '{') depth += 1;
    else if (c === '}') { depth -= 1; if (depth === 0) return k; }
  }
  return -1;
}
function extractFn(src, head) {
  const i = src.indexOf(head);
  assert.ok(i > 0, `not found: ${head}`);
  const open = src.indexOf('{', i + head.length - 1);
  return src.slice(i, closingBrace(src, open) + 1);
}

test('/19 = /18 + (a) the new clear/v1 capability, (b) the SAME fix applied to BOTH numbering handlers -- nothing else differs', () => {
  const removeHandler18 = extractFn(V18, `"${REMOVE_CAP}": function (args) {`);
  const removeHandler19 = extractFn(V19, `"${REMOVE_CAP}": function (args) {`);
  assert.notEqual(removeHandler18, removeHandler19, 'the remove handler DID change in /19 -- that is the point of this unit');
  const listMembersFn18 = extractFn(V18, 'function eoListMembers(args) {');
  const listMembersFn19 = extractFn(V19, 'function eoListMembers(args) {');
  assert.notEqual(listMembersFn18, listMembersFn19, 'eoListMembers DID change in /19 too');
  // every OTHER capability's manifest entry + handler is untouched: spot-check a handful spanning the file,
  // the SAME "byte-identical elsewhere" warrant docx-gh292's own /4-through-/18 test already uses.
  for (const cap of ['docx.style.nextLink.write/v1', 'docx.numbering.listDetach.write/v1', 'docx.chart.data.write/v1', 'docx.numbering.levelFormat.read/v1']) {
    assert.equal(extractFn(V18, `"${cap}": function`), extractFn(V19, `"${cap}": function`), cap);
  }
  assert.equal(V19.includes('euro-office-bridge-word-v1/9.3.5.0/19'), true);
});

/** a RANGE object, modelling doc.Search()'s own return shape: its OWN text (which may be a substring hit),
 * and the FULL PARAGRAPH it belongs to (which may be a DIFFERENT, longer text than the range itself). */
function range(ownText, paragraph) {
  return { GetText: () => ownText, GetParagraph: () => paragraph };
}
/** a minimal fake paragraph: its own full text, an optional numbering level, and (for the remove handler) an
 * internal Paragraph.RemoveNumPr(). `numId` models the stored w:numId NumPr.NumId the remove handler reads. */
function paragraph(text, { level = null, numId = null } = {}) {
  const self = {
    text, removed: false,
    GetText: () => self.text,
    GetNumbering: () => (level === null || self.removed ? null : { GetLevelIndex: () => level }),
    Paragraph: { RemoveNumPr() { self.removed = true; }, Pr: { NumPr: numId === null ? null : { NumId: numId } } },
  };
  return self;
}
function fakeBridge(src, { search } = {}) {
  const doc = { Search: search, GetStyle: () => null };
  const api = { GetDocument: () => doc };
  const bridge = vm.runInNewContext(`(function(){ var Api = this.Api; ${src.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, { Api: api }).call({ Api: api });
  return { read: (c, x) => JSON.parse(JSON.stringify(bridge.read(c, x))), write: (c, x) => JSON.parse(JSON.stringify(bridge.write(c, x))) };
}

test('numbering.remove/v1 (/19, FIXED): "Item 1" is unambiguous even though doc.Search returns a substring range from inside "Item 10"', () => {
  const p1 = paragraph('Item 1', { level: 0, numId: 5 });
  const p10 = paragraph('Item 10', { level: 0, numId: 5 });
  // the EXACT shape the real engine's Search produces for a prefix hit: TWO ranges report the SAME own text
  // ("Item 1"), one truly on p1, the other a substring INSIDE p10 -- but GetParagraph(0) on the second still
  // resolves to p10, whose OWN full text is "Item 10", not "Item 1".
  const search = t => (t === 'Item 1' ? [range('Item 1', p1), range('Item 1', p10)] : []);
  const bridge = fakeBridge(V19, { search });
  const r = bridge.write(REMOVE_CAP, { text: 'Item 1', level: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.applied[0], 'numbering-removed');
  assert.equal(p1.removed, true, 'the REAL target lost its numbering');
  assert.equal(p10.removed, false, 'the prefix neighbour is untouched');
});

test('numbering.remove/v1 (/19, FIXED): the SAME dedup -- a paragraph whose own text matches the target TWICE in one Search is still ONE hit, not target-ambiguous', () => {
  const p1 = paragraph('Item 1', { level: 0, numId: 5 });
  // the same paragraph can legitimately produce more than one range hit (e.g. the text occurs more than once
  // inside it) -- the fix dedups by PARAGRAPH OBJECT, so this must still resolve to exactly one target.
  const search = t => (t === 'Item 1' ? [range('Item 1', p1), range('Item 1', p1)] : []);
  const bridge = fakeBridge(V19, { search });
  const r = bridge.write(REMOVE_CAP, { text: 'Item 1', level: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(p1.removed, true);
});

test('numbering.remove/v1 (/19, FIXED): a GENUINE ambiguity (two DIFFERENT paragraphs, each with that EXACT full text) is still target-ambiguous', () => {
  const p1 = paragraph('Item 1', { level: 0, numId: 5 });
  const p2 = paragraph('Item 1', { level: 0, numId: 6 }); // a real duplicate, not a prefix artifact
  const search = t => (t === 'Item 1' ? [range('Item 1', p1), range('Item 1', p2)] : []);
  const bridge = fakeBridge(V19, { search });
  const r = bridge.write(REMOVE_CAP, { text: 'Item 1', level: 0 });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-ambiguous');
  assert.equal(r.count, 2);
  assert.equal(p1.removed, false); assert.equal(p2.removed, false);
});

test('numbering.remove/v1 (/19, FIXED): target-not-found is unaffected -- no range at all still refuses, named', () => {
  const bridge = fakeBridge(V19, { search: () => [] });
  const r = bridge.write(REMOVE_CAP, { text: 'No Such Item', level: 0 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-not-found');
});

test('numbering.remove/v1 (/18, RED CONTROL): the SAME prefix scenario IS wrongly target-ambiguous on the un-fixed handler -- proves the fixture reproduces the real bug, not a fixture artifact', () => {
  const p1 = paragraph('Item 1', { level: 0, numId: 5 });
  const p10 = paragraph('Item 10', { level: 0, numId: 5 });
  const search = t => (t === 'Item 1' ? [range('Item 1', p1), range('Item 1', p10)] : []);
  const bridge = fakeBridge(V18, { search });
  const r = bridge.write(REMOVE_CAP, { text: 'Item 1', level: 0 });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-ambiguous', 'on /18 this unambiguous paragraph was wrongly refused');
});

test('listMembers.read/v1 (/19, FIXED): the SAME prefix scenario resolves to the ONE real paragraph (present:false early-return proves the ambiguity gate passed cleanly)', () => {
  const p1 = paragraph('Item 1'); // GetNumbering() -> null -> present:false, the simplest clean path past the gate
  const p10 = paragraph('Item 10');
  const search = t => (t === 'Item 1' ? [range('Item 1', p1), range('Item 1', p10)] : []);
  const bridge = fakeBridge(V19, { search });
  const r = bridge.read(LISTMEMBERS_CAP, { text: 'Item 1', level: 0 });
  assert.deepEqual(r, { ok: true, value: { present: false } }, JSON.stringify(r));
});

test('listMembers.read/v1 (/18, RED CONTROL): the SAME scenario is wrongly target-ambiguous on the un-fixed handler', () => {
  const p1 = paragraph('Item 1');
  const p10 = paragraph('Item 10');
  const search = t => (t === 'Item 1' ? [range('Item 1', p1), range('Item 1', p10)] : []);
  const bridge = fakeBridge(V18, { search });
  const r = bridge.read(LISTMEMBERS_CAP, { text: 'Item 1', level: 0 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'target-ambiguous');
});

test('both handlers (/19): a decimal prefix pair ("2" / "2.1") is the SAME class of fix, not special-cased to "Item"', () => {
  const p2 = paragraph('2', { level: 0, numId: 7 });
  const p21 = paragraph('2.1', { level: 0, numId: 7 });
  const search = t => (t === '2' ? [range('2', p2), range('2', p21)] : []);
  const bridge = fakeBridge(V19, { search });
  const r = bridge.write(REMOVE_CAP, { text: '2', level: 0 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(p2.removed, true); assert.equal(p21.removed, false);
});
