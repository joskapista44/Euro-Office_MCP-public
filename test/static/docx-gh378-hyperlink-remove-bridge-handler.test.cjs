'use strict';

/**
 * GH #378 U2b-2 -- the word /6 Bridge capability docx.hyperlink.remove.write/v1
 * (documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev6-candidate, built by build-rev6.py).
 * Held here, offline:
 *  - /6 is /5 plus exactly that one capability and its helper: removing the entry, the handler and the
 *    helper from /6, and putting the /5 patchVersion back, gives the /5 block byte for byte (every /5
 *    capability unchanged);
 *  - the contract, run in a vm against a fake editor model built from what the U2b-1 LIVE probe's SOURCE
 *    READING measured (sdkjs/word/sdk-all.js, maintainer's 9.3.5 image; CDocument.prototype.RemoveHyperlink):
 *    removing a hyperlink replaces its ONE content slot with every element it held, in order -- a plain
 *    run, OR (the case the probe's public-API SETUP could not construct) a footnote-reference run, or a
 *    full comment-anchor triple (start/end/reference) that was nested inside it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1');
const WRITE = 'docx.hyperlink.remove.write/v1';
const V5 = fs.readFileSync(path.join(DIR, 'rev5-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');
const V6 = fs.readFileSync(path.join(DIR, 'rev6-candidate', 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

/** the index of the `}` closing the `{` at `open`; strings, regex-free code assumed except the one known literal, escapes skipped */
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
const handlerOf = (src, cap) => { const h = src.indexOf(`"${cap}": function (args) {`); assert.ok(h > 0, `handler ${cap}`); return src.slice(h, closingBrace(src, src.indexOf('{', h + cap.length + 13)) + 1) + ', '; };

test('/6 = /5 + the one capability and its helper: without them, and with the /5 patchVersion, /6 IS the /5 block', () => {
  const h = V6.indexOf('function eoHyperlinkRemove(args) {'); assert.ok(h > 0, 'helper');
  const helper = V6.slice(h, closingBrace(V6, V6.indexOf('{', h)) + 1) + ' ';
  const parts = [entryOf(V6, WRITE), handlerOf(V6, WRITE), helper];
  for (const p of parts) assert.equal(V6.split(p).length, 2, 'each part exactly once');
  let back = V6; for (const p of parts) back = back.replace(p, '');
  back = back.replace('word-v1/9.3.5.0/6"', 'word-v1/9.3.5.0/5"');
  assert.equal(back, V5);
  assert.equal(fs.readFileSync(path.join(DIR, 'rev6-candidate', 'old.txt'), 'utf8'), V5);
  assert.equal(fs.readFileSync(path.join(DIR, 'rev6-candidate', 'new.txt'), 'utf8'), V6);
});

// ---- the fake editor: a content-array model of ONE paragraph level, direct enough to exercise the ----
// ---- SAME property this capability relies on: removing a hyperlink splices its own children into the ----
// ---- parent at its position, unwrapped -- whatever those children were. ----

const run = text => ({ kind: 'run', text });
const footnoteRef = () => ({ kind: 'footnoteRef' });
const endnoteRef = () => ({ kind: 'endnoteRef' });
const commentStart = () => ({ kind: 'commentStart' });
const commentEnd = () => ({ kind: 'commentEnd' });
const commentRef = () => ({ kind: 'commentRef' });
// rev6e (GH #378): the RAW engine shape (ParaHyperlink.Content holds its ParaRun children, each
// carrying its own Content[0].Type -- confirmed by sdk-all.js's ParaRun.prototype.IsFootEndnoteReferenceRun)
// -- a plausible, non-57/73 Type for every OTHER kind, so hasNoteReferenceInContent() sees a
// well-formed (not "unreadable") tree and correctly returns false on it, same as production.
const RAW_NOTE_TYPE = { footnoteRef: 57, endnoteRef: 73 };
const rawContentItemOf = child => ({ Content: [{ Type: RAW_NOTE_TYPE[child.kind] || 1 }] });
const hyperlink = children => ({ kind: 'hyperlink', children, Content: children.map(rawContentItemOf) });
// a run that carries a HYPERLINK complex field (never a 'hyperlink'-classified element -- the field-code
// representation CDocument.RemoveHyperlink's OWN source handles in its OTHER branch, CFieldInstructionHYPERLINK).
const fieldHyperlinkRun = () => ({ kind: 'run', text: '', fieldInstr: 'HYPERLINK' });
const otherFieldRun = () => ({ kind: 'run', text: '', fieldInstr: 'PAGE' });

function textOfItem(item) {
  if (item.kind === 'run') return item.text;
  if (item.kind === 'hyperlink') return item.children.map(textOfItem).join('');
  return '';
}

/** paragraphSpecs: array of content-item arrays (one per paragraph). */
function FakeCFieldInstructionHYPERLINK() {}

function fakeEditor(paragraphSpecs, { removeThrows = false, removeNoOp = false, noDocumentKey = false } = {}) {
  const paragraphs = paragraphSpecs.map(content => ({ content: content.map(c => ({ ...c })) }));
  const paraText = p => p.content.map(textOfItem).join('');
  const wrapChild = item => {
    // GH #378 rev6b: both getters point at the SAME computed text here (this fake has no separate
    // URL concept) -- the handler now reads GetDisplayedText() for matchText, GetLinkedText() stays
    // for the stale-after-removal re-check's own (unrelated) field name only.
    // rev6d: GetElementsCount/GetElement over the hyperlink's OWN children -- the SAME surface
    // docx-driver.cjs's real read walks (lines 488-501) to find a nested note-reference run, here
    // exercised by hasNoteReference() (build-rev6.py) BEFORE the engine call.
    if (item.kind === 'hyperlink') return { GetClassType: () => 'hyperlink', GetLinkedText: () => item.children.map(textOfItem).join(''), GetDisplayedText: () => item.children.map(textOfItem).join(''), private_GetImpl: () => item, GetElementsCount: () => item.children.length, GetElement: i => (i < 0 || i >= item.children.length ? null : wrapChild(item.children[i])) };
    if (item.kind === 'run' && item.fieldInstr) {
      const instr = item.fieldInstr === 'HYPERLINK' ? new FakeCFieldInstructionHYPERLINK() : {};
      return { GetClassType: () => 'run', Run: { GetComplexField: () => ({ GetInstruction: () => instr }) } };
    }
    // rev6d (GH #378, internal tracker/#ref): a footnote/endnote reference is itself a RUN whose
    // DIRECT style is 'footnote reference' / 'endnote reference' (the SAME classification
    // docx-driver.cjs's own read uses) -- modelled here with that exact shape so hasNoteReference()
    // (build-rev6.py) sees it, while `kindsOf()` below still tracks the item's own `kind` untouched.
    if (item.kind === 'footnoteRef' || item.kind === 'endnoteRef') {
      const styleName = item.kind === 'footnoteRef' ? 'footnote reference' : 'endnote reference';
      return { GetClassType: () => 'run', GetTextPr: () => ({ GetStyle: () => ({ GetName: () => styleName }) }) };
    }
    return { GetClassType: () => item.kind };
  };
  const wrapParagraph = p => ({
    GetClassType: () => 'paragraph',
    GetText: () => `${paraText(p)}\r\n`,
    GetElementsCount: () => p.content.length,
    GetElement: i => (i < 0 || i >= p.content.length ? null : wrapChild(p.content[i])),
  });
  const logicDoc = {
    RemoveHyperlink(oHyperProps) {
      if (removeThrows) throw new Error('boom');
      const raw = oHyperProps.get_InternalHyperlink();
      for (const p of paragraphs) {
        const idx = p.content.indexOf(raw);
        if (idx !== -1) {
          if (removeNoOp) return;
          p.content.splice(idx, 1, ...raw.children);
          return;
        }
      }
    },
  };
  const doc = {
    GetElementsCount: () => paragraphs.length,
    GetElement: i => (i < 0 || i >= paragraphs.length ? null : wrapParagraph(paragraphs[i])),
    // GH #378 rev6b: the real key is `Document`, not `doc` (Object.keys(Api.GetDocument()) ===
    // ["Document"] on the live runtime, a maintainer's the production host R2 LIVE finding) -- the handler reads that key.
    ...(noDocumentKey ? {} : { Document: logicDoc }),
  };
  const ctx = { Api: { GetDocument: () => doc }, CFieldInstructionHYPERLINK: FakeCFieldInstructionHYPERLINK };
  const bridge = vm.runInNewContext(`(function(){ ${V6.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, ctx)();
  const plain = r => JSON.parse(JSON.stringify(r));
  return {
    bridge: { manifest: () => plain(bridge.manifest()), write: (c, x) => plain(bridge.write(c, x)) },
    kindsOf: idx => paragraphs[idx].content.map(c => c.kind),
    textOf: idx => paraText(paragraphs[idx]),
  };
}

test('manifest: the capability is advertised as WRITE/TARGETED on word /6', () => {
  const { bridge } = fakeEditor([[hyperlink([run('alpha')])]]);
  assert.equal(bridge.manifest().patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/6');
  const cap = bridge.manifest().capabilities.find(c => c.id === WRITE);
  assert.equal(cap.kind, 'WRITE'); assert.equal(cap.mutation, 'TARGETED');
});

test('a plain hyperlink: removed, the run survives unwrapped, the text is unchanged', () => {
  const e = fakeEditor([[hyperlink([run('alpha')])]]);
  const r = e.bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true); assert.deepEqual(r.value.applied, ['link-removed']);
  assert.deepEqual(e.kindsOf(0), ['run']);
  assert.equal(e.textOf(0), 'alpha');
});

// ---- rev6d (GH #378, internal tracker/#ref): a footnote/endnote reference NESTED INSIDE the target ----
// ---- hyperlink is now refused BEFORE the engine call -- the engine's own unwrap was measured (a maintainer's ----
// ---- the production host rev6b LIVE run) to silently EMPTY that note's BODY TEXT while the reference run itself (and ----
// ---- the paragraph's noteRefs COUNT) survive untouched; this guard stops the call before that happens. ----

test('rev6d RED/GREEN: a footnote-reference run NESTED INSIDE the hyperlink is now REFUSED, named, mutation NONE (superseded the old "survives unwrapped" expectation -- surviving unwrapped is exactly the shape that hid the body-text loss)', () => {
  const e = fakeEditor([[hyperlink([run('alpha'), footnoteRef()])]]);
  const r = e.bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.reason, 'docx-link-contains-note-reference-unsupported');
  assert.deepEqual(e.kindsOf(0), ['hyperlink'], 'no mutation attempted: the hyperlink is still intact, not unwrapped');
});

test('rev6d: an ENDNOTE reference run NESTED INSIDE the hyperlink is refused the SAME way', () => {
  const e = fakeEditor([[hyperlink([run('alpha'), endnoteRef()])]]);
  const r = e.bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.reason, 'docx-link-contains-note-reference-unsupported');
  assert.deepEqual(e.kindsOf(0), ['hyperlink']);
});

test('rev6d NEG: a footnote reference that is a SIBLING of the hyperlink (not nested inside it) does not trigger the guard -- the link removes cleanly', () => {
  const e = fakeEditor([[hyperlink([run('alpha')]), footnoteRef()]]);
  const r = e.bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(e.kindsOf(0), ['run', 'footnoteRef']);
});

test('rev6d: matchText selects the note-carrying link among several on the same paragraph -- refused; the OTHER, clean link on a separate task still removes normally', () => {
  const e = fakeEditor([[hyperlink([run('alpha'), footnoteRef()]), run(' mid '), hyperlink([run('beta')])]]);
  const r = e.bridge.write(WRITE, { text: 'alpha mid beta', matchText: 'alpha' });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.reason, 'docx-link-contains-note-reference-unsupported');
  assert.deepEqual(e.kindsOf(0), ['hyperlink', 'run', 'hyperlink'], 'neither link touched');
  const e2 = fakeEditor([[hyperlink([run('alpha'), footnoteRef()]), run(' mid '), hyperlink([run('beta')])]]);
  const r2 = e2.bridge.write(WRITE, { text: 'alpha mid beta', matchText: 'beta' });
  assert.equal(r2.ok, true, JSON.stringify(r2), 'the clean link, addressed directly, is unaffected by its sibling');
  assert.deepEqual(e2.kindsOf(0), ['hyperlink', 'run', 'run']);
});

test('a full comment-anchor triple NESTED INSIDE the hyperlink survives the removal, unwrapped, in order', () => {
  const e = fakeEditor([[hyperlink([commentStart(), run('alpha'), commentEnd(), commentRef()])]]);
  const r = e.bridge.write(WRITE, { text: 'alpha' });
  assert.equal(r.ok, true);
  assert.deepEqual(e.kindsOf(0), ['commentStart', 'run', 'commentEnd', 'commentRef']);
});

test('a sibling element (not inside the hyperlink) is untouched by the removal', () => {
  const e = fakeEditor([[run('before '), hyperlink([run('alpha')]), run(' after')]]);
  // GH #378 rev6b: the selector is the paragraph's EXACT full text now (indexOf substring no longer matches)
  const r = e.bridge.write(WRITE, { text: 'before alpha after' });
  assert.equal(r.ok, true);
  assert.deepEqual(e.kindsOf(0), ['run', 'run', 'run']);
  assert.equal(e.textOf(0), 'before alpha after');
});

test('matchText selects among several hyperlinks in the same paragraph; omitted matchText requires exactly one', () => {
  // GH #378 rev6b: the selector is the paragraph's EXACT full text now ('alpha mid beta')
  const e = fakeEditor([[hyperlink([run('alpha')]), run(' mid '), hyperlink([run('beta')])]]);
  const r = e.bridge.write(WRITE, { text: 'alpha mid beta', matchText: 'beta' });
  assert.equal(r.ok, true);
  assert.deepEqual(e.kindsOf(0), ['hyperlink', 'run', 'run']);
  const e2 = fakeEditor([[hyperlink([run('alpha')]), run(' mid '), hyperlink([run('beta')])]]);
  assert.equal(e2.bridge.write(WRITE, { text: 'alpha mid beta' }).reason, 'target-ambiguous');
});

test('refusals: bad-args, target-not-found (no paragraph / no hyperlink / no matching matchText), ambiguous paragraph', () => {
  const e = fakeEditor([[hyperlink([run('alpha')])], [run('plain, no link')]]);
  assert.equal(e.bridge.write(WRITE, {}).reason, 'bad-args');
  assert.equal(e.bridge.write(WRITE, { text: 'alpha', matchText: '' }).reason, 'bad-args');
  assert.equal(e.bridge.write(WRITE, { text: 'no such paragraph' }).reason, 'target-not-found');
  assert.equal(e.bridge.write(WRITE, { text: 'plain, no link' }).reason, 'target-not-found');
  assert.equal(e.bridge.write(WRITE, { text: 'alpha', matchText: 'zzz' }).reason, 'target-not-found');
  const dup = fakeEditor([[run('shared text')], [run('shared text')]]);
  assert.equal(dup.bridge.write(WRITE, { text: 'shared text' }).reason, 'target-ambiguous');
  assert.equal(e.bridge.write(WRITE, { text: 'alpha', extra: 1 }).reason, 'unsupported-property');
});

test('engine failures never report success: RemoveHyperlink throwing, and a no-op removal (write-not-observed)', () => {
  assert.equal(fakeEditor([[hyperlink([run('alpha')])]], { removeThrows: true }).bridge.write(WRITE, { text: 'alpha' }).reason, 'remove-threw');
  const e = fakeEditor([[hyperlink([run('alpha')])]], { removeNoOp: true });
  assert.equal(e.bridge.write(WRITE, { text: 'alpha' }).reason, 'write-not-observed');
  assert.deepEqual(e.kindsOf(0), ['hyperlink'], 'the no-op fault left the hyperlink in place, as the fault intends');
});

test('a missing `doc.Document` (the ApiDocument -> raw CDocument bridge) refuses internal-missing, never a silent success', () => {
  const e = fakeEditor([[hyperlink([run('alpha')])]], { noDocumentKey: true });
  assert.equal(e.bridge.write(WRITE, { text: 'alpha' }).reason, 'internal-missing');
  assert.deepEqual(e.kindsOf(0), ['hyperlink']);
});

// ---- a maintainer's correction #ref point 3: a field-code HYPERLINK is DETECTED (best-effort, no display-text ----
// ---- correlation) and reported as its OWN named reason, distinct from target-not-found. ----

test('a field-code HYPERLINK (no "hyperlink"-classified element at all) is a NAMED reason, not target-not-found', () => {
  const e = fakeEditor([[run('see '), fieldHyperlinkRun(), run(' here')]]);
  // GH #378 rev6b: the selector is the paragraph's EXACT full text now ('see  here', fieldHyperlinkRun's own text is '')
  const r = e.bridge.write(WRITE, { text: 'see  here' });
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'docx-link-field-code-unsupported');
  assert.deepEqual(e.kindsOf(0), ['run', 'run', 'run'], 'detection never mutates the document');
});

test('a field-code HYPERLINK with an UNMATCHED matchText is STILL the named reason, not target-not-found', () => {
  // GH #378 rev6b: the selector is the paragraph's EXACT full text now ('alpha and ', fieldHyperlinkRun's own text is '')
  const e = fakeEditor([[hyperlink([run('alpha')]), run(' and '), fieldHyperlinkRun()]]);
  assert.equal(e.bridge.write(WRITE, { text: 'alpha and ', matchText: 'zzz' }).reason, 'docx-link-field-code-unsupported');
});

test('a DIFFERENT field (not HYPERLINK, e.g. PAGE) in the unit does NOT trigger the field-code reason', () => {
  const e = fakeEditor([[run('page '), otherFieldRun(), run(' here')]]);
  assert.equal(e.bridge.write(WRITE, { text: 'page' }).reason, 'target-not-found');
});

test('a plain hyperlink elsewhere in the SAME unit as an (irrelevant) HYPERLINK field still removes cleanly', () => {
  // GH #378 rev6b: the selector is the paragraph's EXACT full text now ('alpha plus ', fieldHyperlinkRun's own text is '')
  const e = fakeEditor([[hyperlink([run('alpha')]), run(' plus '), fieldHyperlinkRun()]]);
  const r = e.bridge.write(WRITE, { text: 'alpha plus ', matchText: 'alpha' });
  assert.equal(r.ok, true);
  assert.deepEqual(e.kindsOf(0), ['run', 'run', 'run']);
});

// ---- the the production host fixture (U2b-2, assignment): a footnote-ref and a full comment-anchor triple ----
// ---- NESTED INSIDE a <w:hyperlink> cannot be built through the public editor API (the U2b-1 probe's own ----
// ---- SETUP finding) -- written as raw OOXML instead, regeneration proven byte-identical to the committed file. ----
test('the GH #378 nested-link OOXML fixture regenerates byte-identical to the committed file', () => {
  const { execFileSync } = require('node:child_process');
  const os = require('node:os');
  const FIXTURE_DIR = path.join(__dirname, '..', 'fixtures', 'gh378');
  const committed = fs.readFileSync(path.join(FIXTURE_DIR, 'link-nested.docx'));
  const tmp = path.join(os.tmpdir(), `gh378-link-nested-regen-${process.pid}-${Date.now()}.docx`);
  try {
    execFileSync('python3', ['-I', path.join(FIXTURE_DIR, 'make-gh378-link-nested-docx.py'), tmp]);
    const regenerated = fs.readFileSync(tmp);
    assert.equal(regenerated.equals(committed), true, 'regenerating the builder script must give the committed .docx byte-for-byte');
  } finally {
    fs.rmSync(tmp, { force: true });
  }
});

/** minimal ZIP central-directory reader (no dependency) -- the SAME technique test/live/docx-rich-probe.live.cjs's own `unzip` uses. */
function unzipPart(buf, wanted) {
  const zlib = require('node:zlib');
  let eocd = -1;
  for (let i = buf.length - 22; i >= 0; i -= 1) if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('zip: no end of central directory');
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  for (let k = 0; k < count; k += 1) {
    const method = buf.readUInt16LE(off + 10), size = buf.readUInt32LE(off + 20);
    const nl = buf.readUInt16LE(off + 28), el = buf.readUInt16LE(off + 30), cl = buf.readUInt16LE(off + 32);
    const local = buf.readUInt32LE(off + 42);
    const name = buf.slice(off + 46, off + 46 + nl).toString('utf8');
    if (name === wanted) {
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
      const data = buf.slice(start, start + size);
      return (method === 8 ? zlib.inflateRawSync(data) : data).toString('utf8');
    }
    off += 46 + nl + el + cl;
  }
  return null;
}

test('the fixture structurally nests a footnote-reference and a full comment-anchor triple inside their own <w:hyperlink>', () => {
  const FIXTURE = path.join(__dirname, '..', 'fixtures', 'gh378', 'link-nested.docx');
  const doc = unzipPart(fs.readFileSync(FIXTURE), 'word/document.xml');
  assert.ok(doc, 'word/document.xml must be readable from the fixture');
  const hyperlinkBlocks = [...doc.matchAll(/<w:hyperlink\b[^>]*>[\s\S]*?<\/w:hyperlink>/g)].map(m => m[0]);
  // rev6f (GH #378): SIX hyperlinks -- plain, formatted, notein (now styled, word/styles.xml),
  // notein-NO-STYLE (the new rev6f paragraph), commentin, field-adjacent.
  assert.equal(hyperlinkBlocks.length, 6, 'six hyperlinks: plain, formatted, notein, notein-no-style, commentin, field-adjacent');
  const footnoteBlocks = hyperlinkBlocks.filter(b => b.includes('footnoteReference'));
  assert.equal(footnoteBlocks.length, 2, 'two nested footnote-reference runs: P_NOTEIN (styled) and P_NOTEIN_NOSTYLE (bare)');
  assert.equal(footnoteBlocks.filter(b => b.includes('w:rStyle w:val="FootnoteReference"')).length, 1, 'exactly one carries the rStyle');
  assert.equal(footnoteBlocks.filter(b => !b.includes('w:rStyle')).length, 1, 'exactly one carries NO rPr/rStyle at all');
  assert.equal(hyperlinkBlocks.filter(b => b.includes('commentRangeStart') && b.includes('commentRangeEnd') && b.includes('commentReference')).length, 1);
  assert.equal((doc.match(/<w:commentRangeStart\b/g) || []).length, 1);
  assert.equal((doc.match(/fldCharType="begin"/g) || []).length, 1, 'the PAGE field exists, as a SIBLING -- not inside any hyperlink block');
  assert.equal(hyperlinkBlocks.some(b => b.includes('fldChar')), false, 'the field markers are never inside a hyperlink');
});

// rev6f (GH #378, a maintainer's the production host R3 rev6e finding): word/styles.xml now resolves the two style names
// the adapter's own classify() and the Bridge's rev6d check both compare against -- the SAME names
// a real Word document carries by default. 'Strong' / 'CommentReference' stay UNDEFINED (unchanged
// from before this patch, out of scope).
test('the fixture carries a resolvable FootnoteReference/EndnoteReference style, by name', () => {
  const FIXTURE = path.join(__dirname, '..', 'fixtures', 'gh378', 'link-nested.docx');
  const styles = unzipPart(fs.readFileSync(FIXTURE), 'word/styles.xml');
  assert.ok(styles, 'word/styles.xml must be readable from the fixture');
  const styleBlocks = [...styles.matchAll(/<w:style\b[^>]*>[\s\S]*?<\/w:style>/g)].map(m => m[0]);
  const named = (styleId, name) => styleBlocks.some(b => b.includes(`w:styleId="${styleId}"`) && b.includes(`<w:name w:val="${name}"/>`));
  assert.equal(named('FootnoteReference', 'footnote reference'), true);
  assert.equal(named('EndnoteReference', 'endnote reference'), true);
  assert.equal(styles.includes('w:styleId="Strong"'), false, 'Strong stays undefined, unchanged from before rev6f');
  assert.equal(styles.includes('w:styleId="CommentReference"'), false, 'CommentReference stays undefined, unchanged from before rev6f');
});
