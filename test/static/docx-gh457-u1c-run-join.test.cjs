'use strict';

/**
 * GH #457 U1c offline: the #456 body reader (src/server/docx-body-structure.cjs) joins the TEXT of adjacent RUNS: a word split over runs (a bold part of a word, a soft hyphen element between runs) is ONE word, as the real Euro Office / DS render draws it. Before this unit every run was a separate word source
 * and the paragraph was UNPAIRED + TEXT_MISMATCH (the GH #457 U0d capture's soft-hyphen paragraph: `inter` `na` `tio` ... against the render's `internationalization`). The released #456 contract is unchanged for every text whose runs carry their own spaces.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const S = require('../../src/server/docx-body-structure.cjs');

const run = t => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const body = inner => `<w:body><w:p>${inner}</w:p></w:body>`;
const words = xml => S.expectedItems(S.readBody(body(xml))[0].segments).filter(i => i.t === 'word').map(i => i.v);
const text = xml => S.readBody(body(xml))[0].text;

test('a word split over RUNS is one word (in the items AND in the element text); runs that carry their own spaces are unchanged', () => {
  assert.deepEqual(words(`${run('inter')}${run('na')}${run('tional ')}${run('word')}`), ['international', 'word']); assert.equal(text(`${run('inter')}${run('na')}${run('tional ')}${run('word')}`), 'international word');
  assert.deepEqual(words(`${run('plain ')}${run('words ')}${run('only')}`), ['plain', 'words', 'only']); assert.deepEqual(words(`${run('a')}${run(' b')}`), ['a', 'b']);
});

test('what still SEPARATES words: a field, a footnote reference, a tab, a line break (w:br) and the edge of a tracked change -- no merge across them', () => {
  const field = `<w:fldSimple w:instr=" PAGE ">${run('7')}</w:fldSimple>`;
  assert.deepEqual(S.expectedItems(S.readBody(body(`${run('ab')}${field}${run('cd')}`))[0].segments).map(i => (i.t === 'word' ? i.v : `{${i.instr}}`)), ['ab', '{PAGE}', 'cd']);
  assert.deepEqual(words(`${run('ab')}<w:r><w:tab/></w:r>${run('cd')}`), ['ab', 'cd']); assert.deepEqual(words(`${run('ab')}<w:r><w:br/></w:r>${run('cd')}`), ['ab', 'cd']); assert.deepEqual(words(`${run('ab')}<w:r><w:br w:type="page"/></w:r>${run('cd')}`), ['ab', 'cd']);
  assert.deepEqual(words(`${run('ab')}<w:del w:id="1"><w:r><w:delText>cd</w:delText></w:r></w:del>${run('ef')}`), ['ab', 'cd', 'ef']);
  assert.deepEqual(words(`${run('x')}<w:ins w:id="2">${run('y')}${run('z')}</w:ins>`), ['x', 'yz']);
});

test('the soft hyphen ELEMENT between runs (w:softHyphen, no text) does not split the word; a no-break space still keeps its run as one word (U1b)', () => {
  const soft = '<w:r><w:softHyphen/></w:r>'; assert.deepEqual(words(`${run('inter')}${soft}${run('na')}${soft}${run('tion')}`), ['internation']);
  assert.deepEqual(words(run('a b')), ['ab']);
});

test('RED on the released reader: the same runs read as SEVERAL words (the check that fails before this unit) -- the pre-change reader is the join-less one, so a run boundary inside a word is the only way two adjacent run texts differ from their concatenation here', () => {
  const two = S.readBody(body(`${run('inter')}${run('na')}`))[0]; assert.equal(two.segments.length, 2); assert.equal(S.expectedItems(two.segments).length, 1);
});
