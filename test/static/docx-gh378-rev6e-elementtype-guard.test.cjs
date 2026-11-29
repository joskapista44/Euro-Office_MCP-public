'use strict';

/**
 * GH #378 rev6e (internal assignment, tracker comment #ref/#ref): the rev6d guard
 * (`hasNoteReference`, build-rev6.py) classifies a footnote/endnote reference run by its
 * RESOLVED STYLE NAME ('footnote reference' / 'endnote reference') -- the SAME classification
 * docx-driver.cjs's own read already uses. The the production host LIVE run of rev6d (R3, the lab-/endnote-in-
 * link fixture) measured this check MISSING a genuine note-reference run: the fixture's run carries
 * `<w:rStyle w:val="FootnoteReference"/>` but the document has no styles.xml defining that style's
 * NAME, so `GetStyle()` resolves to nothing and the style-name comparison never fires
 * (DISPATCHED_OUTCOME_UNKNOWN, L3 FAIL INTEGRAL_PRESERVATION_NOT_PROVEN -- the engine's own unwrap
 * still silently emptied the note's body text, same as the pre-rev6d bug).
 *
 * The engine's OWN classification does not depend on a style at all: sdk-all.js,
 * `ParaRun.prototype.IsFootEndnoteReferenceRun` = `this.Content[0].Type === para_FootnoteReference`
 * (measured = 57) `|| ... === para_EndnoteReference` (measured = 73). rev6e adds
 * `hasNoteReferenceInContent`, walking the resolved target's raw `.Content` tree (the same object
 * `private_GetImpl()` returns, immediately before the RemoveHyperlink call) for either Type,
 * recursively, depth-limited; an unreadable top-level `.Content` (not an array) fails closed as
 * `internal-missing`.
 *
 * This file is the RED/GREEN proof, in the SAME shape as docx-gh378-bridge-handler-vm.test.cjs:
 * OLD_BLOCK is the rev6d state frozen to disk BEFORE this fix (bridge-block.rev6d-snapshot.js,
 * byte-identical to bridge-block.js at the moment the snapshot was taken -- verified below), run
 * against a fake whose PUBLIC surface (GetElementsCount/GetElement, the style-check's own path) is
 * clean -- no run, no style -- while its RAW `.Content` carries the hidden Type marker the style
 * check cannot see. OLD must still remove (RED: the live bug, reproduced offline). NEW must refuse,
 * named, mutation NONE (GREEN).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1', 'rev6-candidate');
const WRITE = 'docx.hyperlink.remove.write/v1';

const OLD_BLOCK = fs.readFileSync(path.join(DIR, 'bridge-block.rev6d-snapshot.js'), 'utf8').replace(/,\s*$/, '');
const NEW_BLOCK = fs.readFileSync(path.join(DIR, 'bridge-block.js'), 'utf8').replace(/,\s*$/, '');

/** the index of the `}` closing the `{` at `open` (the SAME brace-matcher the other rev6 test files use). */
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
function helperTextOf(block) {
  const h = block.indexOf('function eoHyperlinkRemove(');
  assert.ok(h > 0, 'eoHyperlinkRemove helper must be present');
  return block.slice(h, closingBrace(block, block.indexOf('{', h)) + 1);
}
const OLD_HELPER = helperTextOf(OLD_BLOCK);
const NEW_HELPER = helperTextOf(NEW_BLOCK);

/** a sanity check on the two inputs themselves, before trusting what they prove below. */
assert.ok(!OLD_HELPER.includes('hasNoteReferenceInContent') && !OLD_BLOCK.includes('para_FootnoteReference'), 'OLD_HELPER must be the pre-rev6e (rev6d) handler, with no element-Type check yet');
assert.ok(NEW_HELPER.includes('hasNoteReferenceInContent') && NEW_BLOCK.includes('para_FootnoteReference') && NEW_BLOCK.includes('para_EndnoteReference'), 'NEW_HELPER must be the rev6e-fixed handler');
// OLD_HELPER must still carry the rev6d style check (unreplaced, only ADDED to in rev6e).
assert.ok(OLD_HELPER.includes('function hasNoteReference(link)') && NEW_HELPER.includes('function hasNoteReference(link)'), 'the rev6d style-based check stays in both');

/**
 * ONE paragraph holding ONE hyperlink. The hyperlink's PUBLIC surface (GetElementsCount/GetElement)
 * is deliberately EMPTY -- the rev6d style check (`hasNoteReference`, which walks exactly that
 * surface) sees nothing and returns false either way. `rawContent` is attached as the raw object's
 * OWN `.Content` (what `private_GetImpl()` returns, before any Bridge handler touches it) -- the
 * ONLY place rev6e's `hasNoteReferenceInContent` looks.
 */
function fakeHyperlinkParagraph({ paraText = 'alpha', linkText = 'alpha', rawContent } = {}) {
  const removed = { value: false };
  const link = {
    Content: rawContent,
    GetClassType: () => 'hyperlink',
    GetLinkedText: () => linkText,
    GetDisplayedText: () => linkText,
    GetElementsCount: () => 0,
    GetElement: () => null,
    private_GetImpl: () => link,
  };
  const content = [link];
  const paragraph = {
    GetClassType: () => 'paragraph',
    GetText: () => `${paraText}\r\n`,
    GetElementsCount: () => content.length,
    GetElement: i => (i < 0 || i >= content.length ? null : content[i]),
  };
  const run = { GetClassType: () => 'run' };
  const RemoveHyperlink = oHyperProps => {
    const raw = oHyperProps.get_InternalHyperlink();
    const idx = content.indexOf(raw);
    if (idx !== -1) { content.splice(idx, 1, run); removed.value = true; }
  };
  const doc = {
    GetElementsCount: () => 1,
    GetElement: i => (i === 0 ? paragraph : null),
    Document: { RemoveHyperlink },
  };
  const ctx = { Api: { GetDocument: () => doc }, CFieldInstructionHYPERLINK: function () {} };
  return { ctx, removed, stillHasLink: () => content[0] === link };
}

function runHandler(block, ctx, args) {
  const bridge = vm.runInNewContext(`(function(){ ${block.replace('Api.GetEuroOfficeBridge = ', 'var f = ')}; return f(); })`, ctx)();
  return JSON.parse(JSON.stringify(bridge.write(WRITE, args)));
}

test('rev6e RED/GREEN -- Content:[{Type:57}] (footnote reference, NO resolvable style name): OLD silently removes (RED, the the production host R3 bug reproduced), NEW refuses named, mutation NONE (GREEN)', () => {
  const old = fakeHyperlinkParagraph({ rawContent: [{ Type: 57 }] });
  const rOld = runHandler(OLD_BLOCK, old.ctx, { text: 'alpha' });
  assert.equal(rOld.ok, true, `RED: ${JSON.stringify(rOld)}`);
  assert.equal(old.removed.value, true);
  assert.equal(old.stillHasLink(), false, 'RED: the old handler unwrapped the hyperlink -- the live body-text loss this guard exists to prevent');

  const fresh = fakeHyperlinkParagraph({ rawContent: [{ Type: 57 }] });
  const rNew = runHandler(NEW_BLOCK, fresh.ctx, { text: 'alpha' });
  assert.equal(rNew.ok, false, `GREEN: ${JSON.stringify(rNew)}`);
  assert.equal(rNew.reason, 'docx-link-contains-note-reference-unsupported');
  assert.equal(fresh.removed.value, false);
  assert.equal(fresh.stillHasLink(), true, 'GREEN: no mutation attempted');
});

test('rev6e: Content:[{Type:73}] (endnote reference, NO resolvable style name) is refused the SAME way', () => {
  const old = fakeHyperlinkParagraph({ rawContent: [{ Type: 73 }] });
  assert.equal(runHandler(OLD_BLOCK, old.ctx, { text: 'alpha' }).ok, true, 'RED');

  const fresh = fakeHyperlinkParagraph({ rawContent: [{ Type: 73 }] });
  const rNew = runHandler(NEW_BLOCK, fresh.ctx, { text: 'alpha' });
  assert.equal(rNew.ok, false, `GREEN: ${JSON.stringify(rNew)}`);
  assert.equal(rNew.reason, 'docx-link-contains-note-reference-unsupported');
  assert.equal(fresh.stillHasLink(), true);
});

test('rev6e NEG: Content:[{Type:1}] (an ordinary content item, not a note reference) removes cleanly on BOTH -- the guard does not fire on plain content', () => {
  const old = fakeHyperlinkParagraph({ rawContent: [{ Type: 1 }] });
  assert.equal(runHandler(OLD_BLOCK, old.ctx, { text: 'alpha' }).ok, true);

  const fresh = fakeHyperlinkParagraph({ rawContent: [{ Type: 1 }] });
  const rNew = runHandler(NEW_BLOCK, fresh.ctx, { text: 'alpha' });
  assert.equal(rNew.ok, true, `unexpected refusal: ${JSON.stringify(rNew)}`);
  assert.equal(fresh.stillHasLink(), false);
});

test('rev6e: the Type marker nested ONE LEVEL DEEPER (a run-shaped wrapper around the real character-item Content array, the actual engine shape -- ParaHyperlink.Content holds ParaRun, ParaRun.Content[0].Type is the marker) is still found by the recursive walk', () => {
  const fresh = fakeHyperlinkParagraph({ rawContent: [{ Content: [{ Type: 57 }] }] });
  const rNew = runHandler(NEW_BLOCK, fresh.ctx, { text: 'alpha' });
  assert.equal(rNew.ok, false, `GREEN (nested): ${JSON.stringify(rNew)}`);
  assert.equal(rNew.reason, 'docx-link-contains-note-reference-unsupported');
  assert.equal(fresh.stillHasLink(), true);

  // NEG companion at the same nesting depth: no Type:57/73 anywhere in the tree -> removes cleanly
  const clean = fakeHyperlinkParagraph({ rawContent: [{ Content: [{ Type: 1 }] }] });
  assert.equal(runHandler(NEW_BLOCK, clean.ctx, { text: 'alpha' }).ok, true);
});

test('rev6e: an unreadable raw Content (not an array) fails closed as internal-missing on NEW -- the OLD handler never looked at raw.Content at all, so it still removes (unaffected, named here only to show the two checks are independent)', () => {
  const old = fakeHyperlinkParagraph({ rawContent: undefined });
  assert.equal(runHandler(OLD_BLOCK, old.ctx, { text: 'alpha' }).ok, true, 'OLD never reads raw.Content; unaffected by its shape');

  const fresh = fakeHyperlinkParagraph({ rawContent: undefined });
  const rNew = runHandler(NEW_BLOCK, fresh.ctx, { text: 'alpha' });
  assert.equal(rNew.ok, false, `${JSON.stringify(rNew)}`);
  assert.equal(rNew.reason, 'internal-missing');
  assert.equal(fresh.stillHasLink(), true, 'fail-closed: no mutation attempted on an unreadable structure');
});
