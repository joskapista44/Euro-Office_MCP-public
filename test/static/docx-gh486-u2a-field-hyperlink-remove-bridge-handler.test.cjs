'use strict';

/**
 * GH #486 U2a -- the word /9 Bridge candidate (documentserver-patches/9.3.5.0/euro-office-bridge-
 * word-v1/rev9-candidate, built by build-rev9.py) extends the EXISTING docx.hyperlink.remove.write/v1
 * handler to resolve and remove a HYPERLINK-type FIELD (w:fldSimple/w:fldChar), not just an ordinary
 * <w:hyperlink>. NOT a RED/GREEN against a known-correct engine answer for the field mechanics
 * themselves -- #486 U1c-U1g's own LIVE runs already proved the underlying engine calls (content-
 * based field resolution via GetAllFields, RemoveHyperlink for a complex field, container-unwrap for
 * a simple one); this file proves the HANDLER'S OWN wiring (resolution, dispatch routing,
 * matchText correlation, ambiguity, fail-closed naming) against a fake engine model built from that
 * SAME source-read shape -- the SAME boundary every prior bridge-handler test in this family draws.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1');
const WRITE = 'docx.hyperlink.remove.write/v1';
const V8 = fs.readFileSync(path.join(DIR, 'rev8-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');
const V9 = fs.readFileSync(path.join(DIR, 'rev9-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

/** the index of the `}` closing the `{` at `open`; strings, regex-free code assumed except the one known literal, escapes skipped -- the SAME helper docx-gh378-hyperlink-remove-bridge-handler.test.cjs already uses. */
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
const entryOf = (src, cap) => { const e = src.indexOf(`{ id: "${cap}"`); assert.ok(e > 0, `manifest entry ${cap}`); return src.slice(e, closingBrace(src, e) + 1) + ', '; };

test('/9 = /8, with the SAME capability entry (text changed in place, not a new entry) -- the registry still carries exactly one docx.hyperlink.remove.write/v1 entry', () => {
  assert.equal(V8.split(`{ id: "${WRITE}"`).length, 2, '/8 has exactly one entry');
  assert.equal(V9.split(`{ id: "${WRITE}"`).length, 2, '/9 STILL has exactly one entry -- the handler was upgraded in place, not duplicated');
  const e9 = entryOf(V9, WRITE);
  assert.match(e9, /GH #486 U2a/, 'the semanticContract text names the U2a extension');
  assert.ok(fs.readFileSync(path.join(DIR, 'rev9-candidate', 'old.txt'), 'utf8') === V8);
});

// ---- fake editor: a HYPERLINK-type field container (ParaField/CComplexField shape) + the raw ----
// ---- paragraph's own GetAllFields/RemoveFromContent/AddToContent -- the SAME surface #486 U1c-U1g's ----
// ---- own LIVE-confirmed mechanics operate on, never through GetElement/GetClassType. ----

/** `fieldSpec`: null (no field at all) | { kind: 'simple'|'complex', displayText, isHyperlink }.
 * `ordinaryLinks`: [{ text }] -- ordinary <w:hyperlink> children, modelled the SAME minimal way the
 * pre-U2a handler test already does (GetClassType()==='hyperlink', GetDisplayedText, private_GetImpl). */
function fakeFieldParagraph(text, fieldSpec, ordinaryLinks = []) {
  const content = [];
  let container = null;
  if (fieldSpec) {
    const instruction = {
      ToString: () => (fieldSpec.isHyperlink === false ? 'PAGE' : `HYPERLINK "https://example.invalid"`),
      GetComplexField: () => (fieldSpec.kind === 'complex' ? {} : null),
    };
    const displayElements = [{ GetText: () => fieldSpec.displayText }];
    container = {
      instruction,
      GetInstruction: () => instruction,
      GetParent: () => rawParagraph,
      GetPosInParent: () => content.indexOf(container),
      GetElementsCount: () => displayElements.length,
      GetElement: i => (i < 0 || i >= displayElements.length ? null : displayElements[i]),
    };
    content.push(container);
  }
  const rawParagraph = {
    GetAllFields: (isUseSelection, arr) => { if (container && content.includes(container)) arr.push(container); },
    RemoveFromContent: (pos, count) => { content.splice(pos, count); },
    AddToContent: (pos, el) => { content.splice(pos, 0, el); },
  };
  const linkObjs = ordinaryLinks.map(l => ({
    GetClassType: () => 'hyperlink', GetDisplayedText: () => l.text, GetLinkedText: () => l.text,
    private_GetImpl: () => ({ marker: l.text }), GetElementsCount: () => 0, GetElement: () => null,
  }));
  return {
    GetClassType: () => 'paragraph',
    GetText: () => `${text}\r\n`,
    GetElementsCount: () => linkObjs.length,
    GetElement: i => (i < 0 || i >= linkObjs.length ? null : linkObjs[i]),
    Paragraph: rawParagraph,
    _content: content,
    _fieldStillPresent: () => content.includes(container),
  };
}

function fakeEditor(paragraphSpecs, { removeHyperlinkThrows = false } = {}) {
  const paragraphs = paragraphSpecs;
  const logicDoc = {
    RemoveHyperlink(oHyperProps) {
      if (removeHyperlinkThrows) throw new Error('boom');
      const target = oHyperProps.get_InternalHyperlink();
      for (const p of paragraphs) {
        // ordinary hyperlink: target is the private_GetImpl() marker object -- not modelled further
        // here (this file is about the FIELD path; the ordinary-link splice is already covered by
        // docx-gh378-hyperlink-remove-bridge-handler.test.cjs's own fakeEditor).
        // complex field: target IS the instruction object a container's GetInstruction() returned.
        const idx = p._content.findIndex(c => c.instruction === target);
        if (idx !== -1) { p._content.splice(idx, 1, { GetText: () => p._content[idx].GetElement(0).GetText() }); return; }
      }
    },
  };
  const doc = { GetElementsCount: () => paragraphs.length, GetElement: i => (i < 0 || i >= paragraphs.length ? null : paragraphs[i]), Document: logicDoc };
  const ctx = { Api: { GetDocument: () => doc } };
  const bridge = vm.runInNewContext(`(function(){ ${V9.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, ctx)();
  const plain = r => JSON.parse(JSON.stringify(r));
  return { bridge: { write: (c, x) => plain(bridge.write(c, x)) } };
}

test('GREEN: a SIMPLE field (w:fldSimple) HYPERLINK is resolved by content and removed via container-unwrap (never RemoveHyperlink)', () => {
  const para = fakeFieldParagraph('P1', { kind: 'simple', displayText: 'click here', isHyperlink: true });
  const { bridge } = fakeEditor([para], { removeHyperlinkThrows: true }); // RemoveHyperlink must NEVER be called for a simple field
  const r = bridge.write(WRITE, { text: 'P1' });
  assert.equal(r.ok, true);
  assert.deepEqual(r.value, { applied: ['link-removed'] });
  assert.equal(para._fieldStillPresent(), false, 'the container was spliced out of the paragraph content');
});

test('GREEN: a COMPLEX field (w:fldChar) HYPERLINK is resolved by content and removed via the SAME engine RemoveHyperlink call ordinary links use', () => {
  const para = fakeFieldParagraph('P1', { kind: 'complex', displayText: 'click here', isHyperlink: true });
  const { bridge } = fakeEditor([para]);
  const r = bridge.write(WRITE, { text: 'P1' });
  assert.equal(r.ok, true);
  assert.deepEqual(r.value, { applied: ['link-removed'] });
  assert.equal(para._fieldStillPresent(), false);
});

test('GREEN: matchText correlates against the field\'s OWN displayed text, the same way as an ordinary link\'s', () => {
  const para = fakeFieldParagraph('P1', { kind: 'simple', displayText: 'click here', isHyperlink: true });
  const { bridge } = fakeEditor([para]);
  const r = bridge.write(WRITE, { text: 'P1', matchText: 'click here' });
  assert.equal(r.ok, true);
});

test('NEGATIVE CONTROL: matchText that does not match the field\'s displayed text refuses target-not-found, no mutation', () => {
  const para = fakeFieldParagraph('P1', { kind: 'simple', displayText: 'click here', isHyperlink: true });
  const { bridge } = fakeEditor([para]);
  const r = bridge.write(WRITE, { text: 'P1', matchText: 'something else' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-not-found');
  assert.equal(para._fieldStillPresent(), true, 'no mutation on a refusal');
});

test('NEGATIVE CONTROL: a field whose instruction content does NOT identify as HYPERLINK (e.g. PAGE) falls through to target-not-found -- never guessed, never removed', () => {
  const para = fakeFieldParagraph('P1', { kind: 'simple', displayText: '3', isHyperlink: false });
  const { bridge } = fakeEditor([para], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'P1' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-not-found');
  assert.equal(para._fieldStillPresent(), true);
});

test('NEGATIVE CONTROL: a paragraph with BOTH an ordinary hyperlink and a HYPERLINK field (no matchText) refuses target-ambiguous, no mutation', () => {
  const para = fakeFieldParagraph('P1', { kind: 'simple', displayText: 'field text', isHyperlink: true }, [{ text: 'link text' }]);
  const { bridge } = fakeEditor([para], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'P1' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-ambiguous');
  assert.equal(para._fieldStillPresent(), true);
});

test('NEGATIVE CONTROL: matchText that matches BOTH an ordinary link and a field (different texts colliding is not modelled, but the ambiguity path itself is exercised via two same-text fields) refuses target-ambiguous', () => {
  // two simple-field-shaped paragraphs are not the point here; this exercises the SAME-paragraph
  // ambiguity branch by giving the ordinary link and the field THE SAME displayed text.
  const para = fakeFieldParagraph('P1', { kind: 'simple', displayText: 'same text', isHyperlink: true }, [{ text: 'same text' }]);
  const { bridge } = fakeEditor([para], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'P1', matchText: 'same text' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-ambiguous');
});

test('GREEN: a throw from RemoveHyperlink (complex field path) is caught and reported named (remove-threw), never propagated', () => {
  const para = fakeFieldParagraph('P1', { kind: 'complex', displayText: 'click here', isHyperlink: true });
  const { bridge } = fakeEditor([para], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'P1' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'remove-threw');
  assert.ok(r.error.includes('boom'));
  assert.equal(para._fieldStillPresent(), true, 'a thrown removal leaves the field in place');
});

test('RED CONTROL: a paragraph with NEITHER an ordinary hyperlink NOR any field at all refuses target-not-found', () => {
  const para = fakeFieldParagraph('P1', null, []);
  const { bridge } = fakeEditor([para], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'P1' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'target-not-found');
});

test('bad-args / target-not-found (paragraph text itself absent) are unchanged from the pre-U2a handler', () => {
  const { bridge } = fakeEditor([fakeFieldParagraph('OTHER', null, [])]);
  assert.equal(bridge.write(WRITE, {}).reason, 'bad-args');
  assert.equal(bridge.write(WRITE, { text: 'P1' }).reason, 'target-not-found');
});
