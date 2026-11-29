'use strict';

/**
 * GH #486 U2b -- the word /9 Bridge candidate
 * (documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev9-candidate, build-rev9.py)
 * no longer unconditionally refuses a note-reference-containing remove_link target (ordinary
 * hyperlink OR HYPERLINK-type field). Instead it routes to a NOTE-SAFE container-unwrap: the
 * SAME splice U2a already uses for a simple field, with the engine's own
 * LogicDocument.ClearNotesOnPreDelete flag saved/disabled/restored around it (#486 U1f's own
 * LIVE-confirmed technique, source-read root cause: Paragraph.prototype.Internal_Content_Remove2
 * calls .PreDelete() on every removed item, which cascades into footnote.ClearContent(true)
 * UNCONDITIONALLY unless that flag says otherwise).
 *
 * NOT a RED/GREEN against a known-correct engine answer for whether the flag toggle itself
 * preserves a note's body text on the REAL engine -- that is #486 U1f's own LIVE finding, already
 * measured. This file proves the HANDLER'S OWN wiring: which branch each shape routes to, that
 * RemoveHyperlink is never called when a note reference is present, that the flag is saved and
 * restored (never left disabled), and that the flag is untouched when no note reference is
 * involved (so the existing, already-proven non-note removal paths stay byte-identical) -- the
 * SAME boundary every prior bridge-handler test in this family draws.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1');
const WRITE = 'docx.hyperlink.remove.write/v1';
const V9 = fs.readFileSync(path.join(DIR, 'rev9-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

// ---- content model -------------------------------------------------------------------------

const run = text => ({ kind: 'run', text });
const footnoteRef = () => ({ kind: 'footnoteRef' });
const endnoteRef = () => ({ kind: 'endnoteRef' });
// rev6e shape, reused (docx-gh378-hyperlink-remove-bridge-handler.test.cjs): ParaHyperlink.Content
// holds its ParaRun children, each carrying its own Content[0].Type -- a plausible, non-57/73
// Type for 'run' items, so hasNoteReferenceInContent() sees a well-formed tree.
const RAW_NOTE_TYPE = { footnoteRef: 57, endnoteRef: 73 };
const rawContentItemOf = child => ({ Content: [{ Type: RAW_NOTE_TYPE[child.kind] || 1 }] });
const hyperlink = children => ({ kind: 'hyperlink', children, Content: children.map(rawContentItemOf) });
const field = (fieldKind, children, isHyperlink = true) => ({ kind: 'field', fieldKind, children, isHyperlink });

function textOfItem(item) {
  if (item.kind === 'run') return item.text;
  if (item.kind === 'hyperlink') return item.children.map(textOfItem).join('');
  return '';
}

/** A field/hyperlink child, OR a top-level hyperlink/run -- the SAME GetClassType/GetTextPr shape
 * every prior test in this family uses for a note-reference run (direct style name, no deep tree
 * needed for the field path: fieldContainsNoteRef walks the container's own children directly). */
// Mutates and returns `item` ITSELF (never a fresh wrapper object) -- a note-safe unwrap re-inserts
// exactly what GetElement(i) returned via AddToContent, and kindsOf()'s own post-splice inspection
// needs `.kind` to still be there on whatever lands back in `p.content`/`p.fields`, the SAME way
// the real engine's own content array holds the SAME object before and after a splice.
function wrapChild(item) {
  if (item.kind === 'run') {
    item.GetClassType = () => 'run';
    item.GetText = () => item.text;
    return item;
  }
  if (item.kind === 'footnoteRef' || item.kind === 'endnoteRef') {
    const styleName = item.kind === 'footnoteRef' ? 'footnote reference' : 'endnote reference';
    item.GetClassType = () => 'run';
    item.GetTextPr = () => ({ GetStyle: () => ({ GetName: () => styleName }) });
    return item;
  }
  throw new Error('unsupported child kind for wrapChild: ' + item.kind);
}

function wrapHyperlink(item) {
  return {
    GetClassType: () => 'hyperlink',
    GetDisplayedText: () => item.children.map(textOfItem).join(''),
    GetLinkedText: () => item.children.map(textOfItem).join(''),
    private_GetImpl: () => item,
    GetElementsCount: () => item.children.length,
    GetElement: i => (i < 0 || i >= item.children.length ? null : wrapChild(item.children[i])),
  };
}

function wrapField(item, content) {
  const instruction = {
    ToString: () => (item.isHyperlink === false ? 'PAGE' : 'HYPERLINK "https://example.invalid"'),
    GetComplexField: () => (item.fieldKind === 'complex' ? {} : null),
  };
  let container;
  container = {
    instruction,
    GetInstruction: () => instruction,
    GetParent: () => ({
      RemoveFromContent: (pos, count) => { content.splice(pos, count); },
      AddToContent: (pos, el) => { content.splice(pos, 0, el); },
    }),
    GetPosInParent: () => content.indexOf(container),
    GetElementsCount: () => item.children.length,
    GetElement: i => (i < 0 || i >= item.children.length ? null : wrapChild(item.children[i])),
  };
  return container;
}

/** paragraphSpecs: array of content-item arrays (one per paragraph); a `field(...)` item is
 * resolved through Paragraph.GetAllFields, NEVER through GetElementsCount/GetElement on the
 * paragraph itself (the SAME structural split #486 U2a's own driver read relies on). */
function fakeEditor(paragraphSpecs, { removeHyperlinkThrows = false, unwrapThrows = false, isDocumentEditor = true, initialFlag = true } = {}) {
  const paragraphs = paragraphSpecs.map(content => ({ content: content.filter(c => c.kind !== 'field'), fields: content.filter(c => c.kind === 'field') }));
  // the paragraph's OWN rendered text includes a field's displayed content too (a field renders
  // inline, the SAME as a run or a hyperlink's children) -- even though a field is resolved
  // through a SEPARATE engine walk (GetAllFields, never GetElementsCount/GetElement on the
  // paragraph itself), it is not a separate TEXT.
  const paraText = p => p.content.map(textOfItem).join('') + p.fields.map(f => f.children.map(textOfItem).join('')).join('');
  const wrapParagraph = p => {
    const rawParagraph = {
      GetAllFields: (isUseSelection, arr) => { for (const f of p.fields) if (p._fieldContainers.has(f)) arr.push(p._fieldContainers.get(f)); },
    };
    return {
      GetClassType: () => 'paragraph',
      GetText: () => `${paraText(p)}\r\n`,
      GetElementsCount: () => p.content.length,
      GetElement: i => (i < 0 || i >= p.content.length ? null : (p.content[i].kind === 'hyperlink' ? wrapHyperlink(p.content[i]) : wrapChild(p.content[i]))),
      Paragraph: rawParagraph,
    };
  };
  for (const p of paragraphs) {
    p._fieldContainers = new Map();
    for (const f of p.fields) p._fieldContainers.set(f, wrapField(f, p.fields));
  }
  const flagLog = [];
  let flag = initialFlag;
  const logicDoc = {
    IsDocumentEditor: () => isDocumentEditor,
    get ClearNotesOnPreDelete() { return flag; },
    set ClearNotesOnPreDelete(v) { flag = v; flagLog.push(v); },
    RemoveHyperlink(oHyperProps) {
      if (removeHyperlinkThrows) throw new Error('boom');
      const target = oHyperProps.get_InternalHyperlink();
      for (const p of paragraphs) {
        const idx = p.content.indexOf(target);
        if (idx !== -1) { p.content.splice(idx, 1, ...target.children); return; }
        for (const [fKey, container] of p._fieldContainers) {
          if (container.instruction === target) { p._fieldContainers.delete(fKey); p.fields.splice(p.fields.indexOf(fKey), 1); return; }
        }
      }
    },
  };
  // the field-container splice (unwrapHyperlinkFieldContainer) calls GetParent().RemoveFromContent/
  // AddToContent -- modelled on `p.fields` itself (field containers are not members of p.content).
  for (const p of paragraphs) {
    for (const f of p.fields) {
      const container = p._fieldContainers.get(f);
      container.GetParent = () => ({
        RemoveFromContent: (pos, count) => { if (unwrapThrows) throw new Error('splice-boom'); p.fields.splice(pos, count); p._fieldContainers.delete(f); },
        AddToContent: () => {},
      });
      container.GetPosInParent = () => p.fields.indexOf(f);
    }
  }
  // GH #486 U2b: the SAME note-safe unwrap also applies to an ORDINARY hyperlink -- its OWN raw
  // impl (private_GetImpl(), `item` itself) needs the SAME GetParent/GetPosInParent/
  // GetElementsCount/GetElement surface a field container exposes (U1e's own LIVE harness called
  // these directly on `raw = links[0].private_GetImpl()`), splicing against `p.content` itself.
  for (const p of paragraphs) {
    for (const item of p.content) {
      if (item.kind !== 'hyperlink') continue;
      item.GetParent = () => ({
        RemoveFromContent: (pos, count) => { if (unwrapThrows) throw new Error('splice-boom'); p.content.splice(pos, count); },
        AddToContent: (pos, el) => { p.content.splice(pos, 0, el); },
      });
      item.GetPosInParent = () => p.content.indexOf(item);
      item.GetElementsCount = () => item.children.length;
      item.GetElement = i => (i < 0 || i >= item.children.length ? null : wrapChild(item.children[i]));
    }
  }
  const doc = { GetElementsCount: () => paragraphs.length, GetElement: i => (i < 0 || i >= paragraphs.length ? null : wrapParagraph(paragraphs[i])), Document: logicDoc };
  const ctx = { Api: { GetDocument: () => doc } };
  const bridge = vm.runInNewContext(`(function(){ ${V9.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, ctx)();
  const plain = r => JSON.parse(JSON.stringify(r));
  return {
    bridge: { write: (c, x) => plain(bridge.write(c, x)) },
    flagLog,
    kindsOf: idx => paragraphs[idx].content.map(c => c.kind),
    fieldCountOf: idx => paragraphs[idx].fields.length,
  };
}

// ---- ORDINARY hyperlink, note-reference present --------------------------------------------

test('GREEN: a footnote-reference run NESTED INSIDE an ordinary hyperlink no longer refuses -- it is removed via the note-safe unwrap, never RemoveHyperlink', () => {
  const { bridge, flagLog, kindsOf } = fakeEditor([[hyperlink([run('alpha'), footnoteRef()])]], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { applied: ['link-removed'] });
  assert.deepEqual(kindsOf(0), ['run', 'footnoteRef'], 'unwrapped in place, both children survive');
  assert.deepEqual(flagLog, [false, true], 'ClearNotesOnPreDelete disabled around the splice, then restored');
});

test('GREEN: the SAME, for an endnote-reference run nested inside an ordinary hyperlink', () => {
  const { bridge, flagLog, kindsOf } = fakeEditor([[hyperlink([run('alpha'), endnoteRef()])]], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(kindsOf(0), ['run', 'endnoteRef']);
  assert.deepEqual(flagLog, [false, true]);
});

test('NEGATIVE CONTROL (regression): an ordinary hyperlink WITHOUT a note reference is unchanged -- RemoveHyperlink still called, the flag is never touched', () => {
  const { bridge, flagLog, kindsOf } = fakeEditor([[hyperlink([run('alpha')])]]);
  const r = bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(kindsOf(0), ['run']);
  assert.deepEqual(flagLog, [], 'no note reference -> RemoveHyperlink path -> flag never touched');
});

test('NEGATIVE CONTROL: a throw from the note-safe splice itself is caught and reported named (remove-threw), the flag is still restored', () => {
  const { bridge, flagLog } = fakeEditor([[hyperlink([run('alpha'), footnoteRef()])]], { unwrapThrows: true });
  const r = bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'remove-threw');
  assert.ok(r.error.includes('splice-boom'));
  assert.deepEqual(flagLog, [false, true], 'the flag is restored even when the splice itself throws');
});

test('NEGATIVE CONTROL: IsDocumentEditor absent/false -- the flag is never touched (hasFlag false), the splice still proceeds', () => {
  const { bridge, flagLog, kindsOf } = fakeEditor([[hyperlink([run('alpha'), footnoteRef()])]], { removeHyperlinkThrows: true, isDocumentEditor: false });
  const r = bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(kindsOf(0), ['run', 'footnoteRef']);
  assert.deepEqual(flagLog, [], 'no editor -> hasFlag false -> the flag getter/setter is never invoked');
});

// ---- COMPLEX field (w:fldChar), note-reference present inside the field's own content -------

test('GREEN: a footnote-reference run inside a COMPLEX field (w:fldChar) routes to the note-safe unwrap, not RemoveHyperlink', () => {
  const { bridge, flagLog, fieldCountOf } = fakeEditor([[run('see '), field('complex', [run('click here'), footnoteRef()])]], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'see click here' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.value, { applied: ['link-removed'] });
  assert.equal(fieldCountOf(0), 0, 'the field container was spliced out');
  assert.deepEqual(flagLog, [false, true]);
});

test('NEGATIVE CONTROL (regression): a COMPLEX field WITHOUT a note reference is unchanged -- RemoveHyperlink still called, the flag is never touched', () => {
  const { bridge, flagLog, fieldCountOf } = fakeEditor([[run('see '), field('complex', [run('click here')])]]);
  const r = bridge.write(WRITE, { text: 'see click here' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(fieldCountOf(0), 0);
  assert.deepEqual(flagLog, [], 'no note reference -> RemoveHyperlink path -> flag never touched');
});

// ---- SIMPLE field (w:fldSimple): the flag toggle is applied UNCONDITIONALLY -----------------

test('GREEN: a SIMPLE field (w:fldSimple) WITHOUT any note reference still toggles the flag around its (unconditional) container-unwrap -- cheap, harmless, same single splice path', () => {
  const { bridge, flagLog, fieldCountOf } = fakeEditor([[run('see '), field('simple', [run('click here')])]], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'see click here' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(fieldCountOf(0), 0);
  assert.deepEqual(flagLog, [false, true], 'the unconditional toggle fires even with no note reference present');
});

test('GREEN: a SIMPLE field WITH a footnote-reference run inside it -- same unwrap, same flag toggle', () => {
  const { bridge, flagLog, fieldCountOf } = fakeEditor([[run('see '), field('simple', [run('click here'), footnoteRef()])]], { removeHyperlinkThrows: true });
  const r = bridge.write(WRITE, { text: 'see click here' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(fieldCountOf(0), 0);
  assert.deepEqual(flagLog, [false, true]);
});

test('NEGATIVE CONTROL: a throw from a SIMPLE field\'s own splice is caught (remove-threw) and the flag is still restored', () => {
  const { bridge, flagLog } = fakeEditor([[run('see '), field('simple', [run('click here')])]], { unwrapThrows: true });
  const r = bridge.write(WRITE, { text: 'see click here' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'remove-threw');
  assert.deepEqual(flagLog, [false, true]);
});
