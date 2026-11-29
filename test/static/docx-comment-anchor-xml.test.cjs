'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const mod = require('../../src/adapters/docx/comment-anchor-xml.cjs');

const RPR = '<w:rPr/>';
const run = text => `<w:r>${RPR}<w:t>${text}</w:t></w:r>`;
const plainPara = (text, extra = '') => `<w:p>${extra}${run(text)}</w:p>`;
const commentStart = id => `<w:commentRangeStart w:id="${id}"/>`;
const commentEnd = id => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;

test('module exports exactly the expected surface', () => {
  assert.deepEqual(Object.keys(mod).sort(), ['AMBIGUOUS_STORED_MATCH_GAP', 'ANCHOR_AMBIGUOUS', 'ANCHOR_SPAN_GAP', 'CONTAINER_GAP', 'NO_STORED_COMMENTS_PART_GAP', 'NO_STORED_MATCH_GAP', 'anchorTextOf', 'mapToStoredCommentIds', 'resolveAnchorBlockPosition', 'resolveCommentAnchors', 'resolveLiveCommentAnchors', 'storedCommentAnchors', 'storedCommentsIndex', 'storedParagraphSpans', 'textOfEntry']);
});

test('a single ordinary paragraph: anchor at the START of the paragraph (offset 0, named NEG shape)', () => {
  const p = `<w:p>${commentStart('1')}${run('hello world')}${commentEnd('1')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['1'], 'body');
  assert.equal(a.container, 'body');
  assert.equal(a.paragraphText, 'hello world');
  assert.equal(a.ordinalAmongSameText, 0);
  assert.equal(a.totalOccurrencesOfText, 1);
  assert.equal(a.charOffsetInParagraph, 0, 'the marker sits before any <w:t> text -- offset 0');
  assert.equal(a.anchorText, 'hello world');
});

test('a single ordinary paragraph: anchor at the END of the paragraph (named NEG shape)', () => {
  const p = `<w:p>${run('hello world')}${commentStart('2')}${commentEnd('2')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['2'], 'body');
  assert.equal(a.charOffsetInParagraph, 'hello world'.length, 'the marker sits after the full run text');
  assert.equal(a.paragraphText, 'hello world');
});

test('NEG CONTROL: two paragraphs sharing the IDENTICAL text -- ordinalAmongSameText and totalOccurrencesOfText disambiguate which one', () => {
  const p1 = `<w:p>${commentStart('a')}${run('dup-anchor-token')}${commentEnd('a')}</w:p>`;
  const p2 = `<w:p>${commentStart('b')}${run('dup-anchor-token')}${commentEnd('b')}</w:p>`;
  const xml = `<w:document><w:body>${p1}${p2}</w:body></w:document>`;
  const [a1, a2] = mod.storedCommentAnchors(xml, ['a', 'b'], 'body');
  assert.equal(a1.paragraphText, 'dup-anchor-token');
  assert.equal(a2.paragraphText, 'dup-anchor-token');
  assert.equal(a1.ordinalAmongSameText, 0);
  assert.equal(a2.ordinalAmongSameText, 1);
  assert.equal(a1.totalOccurrencesOfText, 2);
  assert.equal(a2.totalOccurrencesOfText, 2);
});

test('NEG CONTROL: a comment anchored inside a TABLE CELL is tagged container:table-cell, never body', () => {
  const cellPara = `<w:p>${commentStart('t1')}${run('cell text')}${commentEnd('t1')}</w:p>`;
  const xml = `<w:document><w:body><w:tbl><w:tr><w:tc>${cellPara}</w:tc></w:tr></w:tbl></w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['t1'], 'body');
  assert.equal(a.container, 'table-cell');
  assert.equal(a.paragraphText, 'cell text');
});

test('NEG CONTROL: a comment anchored inside a LIST ITEM (w:numPr) is tagged container:list-item, never body', () => {
  const numPr = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>';
  const itemPara = `<w:p>${numPr}${commentStart('l1')}${run('item text')}${commentEnd('l1')}</w:p>`;
  const xml = `<w:document><w:body>${itemPara}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['l1'], 'body');
  assert.equal(a.container, 'list-item');
  assert.equal(a.paragraphText, 'item text');
});

test('a comment with no enclosing <w:p> at all is the named CONTAINER_GAP, never a guess', () => {
  const xml = `<w:document><w:body>${commentStart('x')}${commentEnd('x')}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['x'], 'body');
  assert.equal(a.container, mod.CONTAINER_GAP);
  assert.equal(a.paragraphText, null);
  assert.equal(a.ordinalAmongSameText, null);
});

test('resolveAnchorBlockPosition: resolves a body paragraph against a synthetic read_text-shaped blocks array (document order, unique text)', () => {
  const anchor = { paragraphText: 'solo paragraph', ordinalAmongSameText: 0, totalOccurrencesOfText: 1, container: 'body' };
  const blocks = [{ kind: 'heading', level: 1, text: 'Title' }, { kind: 'paragraph', text: 'solo paragraph' }];
  const r = mod.resolveAnchorBlockPosition(anchor, blocks);
  assert.equal(r.resolution, 'resolved');
  assert.equal(r.anchorBlockIndex, 1);
  assert.equal(r.anchorSubPosition, null);
});

test('resolveAnchorBlockPosition: a table-cell anchor resolves to {row,col} subPosition, never a flat index alone', () => {
  const anchor = { paragraphText: 'cell text', ordinalAmongSameText: 0, totalOccurrencesOfText: 1, container: 'table-cell' };
  const blocks = [{ kind: 'paragraph', text: 'intro' }, { kind: 'table', rows: [[{ text: 'cell text' }, { text: 'other cell' }]] }];
  const r = mod.resolveAnchorBlockPosition(anchor, blocks);
  assert.equal(r.resolution, 'resolved');
  assert.equal(r.anchorBlockIndex, 1);
  assert.deepEqual(r.anchorSubPosition, { row: 0, col: 0 });
});

test('resolveAnchorBlockPosition: a list-item anchor resolves to {item} subPosition', () => {
  const anchor = { paragraphText: 'second item', ordinalAmongSameText: 0, totalOccurrencesOfText: 1, container: 'list-item' };
  const blocks = [{ kind: 'list', items: [{ text: 'first item' }, { text: 'second item' }] }];
  const r = mod.resolveAnchorBlockPosition(anchor, blocks);
  assert.equal(r.resolution, 'resolved');
  assert.deepEqual(r.anchorSubPosition, { item: 1 });
});

test('resolveAnchorBlockPosition: a duplicate-text pair resolves EACH anchor to its OWN block via the shared ordinal convention', () => {
  const blocks = [{ kind: 'paragraph', text: 'dup-anchor-token' }, { kind: 'heading', level: 2, text: 'middle' }, { kind: 'paragraph', text: 'dup-anchor-token' }];
  const first = mod.resolveAnchorBlockPosition({ paragraphText: 'dup-anchor-token', ordinalAmongSameText: 0, totalOccurrencesOfText: 2, container: 'body' }, blocks);
  const second = mod.resolveAnchorBlockPosition({ paragraphText: 'dup-anchor-token', ordinalAmongSameText: 1, totalOccurrencesOfText: 2, container: 'body' }, blocks);
  assert.equal(first.anchorBlockIndex, 0);
  assert.equal(second.anchorBlockIndex, 2);
});

test('resolveAnchorBlockPosition: a COUNT MISMATCH between the stored-XML side and the blocks side is ANCHOR_AMBIGUOUS, never a guessed index', () => {
  // the XML side says there are 2 occurrences (totalOccurrencesOfText), but the blocks array
  // (e.g. the HTML projection collapsed/skipped one) only has 1 -- must refuse, not pick the one it has.
  const anchor = { paragraphText: 'mismatched text', ordinalAmongSameText: 0, totalOccurrencesOfText: 2, container: 'body' };
  const blocks = [{ kind: 'paragraph', text: 'mismatched text' }];
  const r = mod.resolveAnchorBlockPosition(anchor, blocks);
  assert.equal(r.resolution, mod.ANCHOR_AMBIGUOUS);
  assert.equal(r.anchorBlockIndex, null);
});

test('resolveAnchorBlockPosition: zero matching candidates is ANCHOR_AMBIGUOUS', () => {
  const anchor = { paragraphText: 'not anywhere', ordinalAmongSameText: 0, totalOccurrencesOfText: 1, container: 'body' };
  const r = mod.resolveAnchorBlockPosition(anchor, [{ kind: 'paragraph', text: 'something else' }]);
  assert.equal(r.resolution, mod.ANCHOR_AMBIGUOUS);
});

test('resolveAnchorBlockPosition: an anchor with the CONTAINER_GAP never attempts a match', () => {
  const r = mod.resolveAnchorBlockPosition({ paragraphText: null, container: mod.CONTAINER_GAP }, [{ kind: 'paragraph', text: 'x' }]);
  assert.equal(r.resolution, mod.ANCHOR_AMBIGUOUS);
});

// ---- GH #484 U4: read_text's REAL shape, bare strings, not {text} ---------------------
// read-tools.cjs's own read_text projection (not a synthetic fixture): `items: b.items.map(i =>
// i.text)` and `rows: b.rows.map(r => r.map(c => c.text))` -- list items and table cells are
// ALREADY flattened to their own bare text by the time a caller sees them. v1 of this join
// assumed an object (`item.text`/`cell.text`), so every real-world table-cell/list-item anchor
// came back ANCHOR_AMBIGUOUS no matter how unique the text was -- the exact LIVE finding below
// reproduces and fixes.

test('textOfEntry: a plain string returns itself; a {text} object returns its .text; null/undefined stay null', () => {
  assert.equal(mod.textOfEntry('bare string'), 'bare string');
  assert.equal(mod.textOfEntry({ text: 'object shape' }), 'object shape');
  assert.equal(mod.textOfEntry(null), null);
  assert.equal(mod.textOfEntry(undefined), null);
});

test('resolveAnchorBlockPosition: a table-cell anchor resolves against read_text\'s REAL shape -- rows of BARE STRINGS, never {text} objects', () => {
  const anchor = { paragraphText: 'cell text', ordinalAmongSameText: 0, totalOccurrencesOfText: 1, container: 'table-cell' };
  const blocks = [{ kind: 'paragraph', text: 'intro' }, { kind: 'table', rows: [['cell text', 'other cell']] }];
  const r = mod.resolveAnchorBlockPosition(anchor, blocks);
  assert.equal(r.resolution, 'resolved');
  assert.equal(r.anchorBlockIndex, 1);
  assert.deepEqual(r.anchorSubPosition, { row: 0, col: 0 });
});

test('resolveAnchorBlockPosition: a list-item anchor resolves against read_text\'s REAL shape -- items of BARE STRINGS', () => {
  const anchor = { paragraphText: 'second item', ordinalAmongSameText: 0, totalOccurrencesOfText: 1, container: 'list-item' };
  const blocks = [{ kind: 'list', ordered: false, items: ['first item', 'second item'] }];
  const r = mod.resolveAnchorBlockPosition(anchor, blocks);
  assert.equal(r.resolution, 'resolved');
  assert.deepEqual(r.anchorSubPosition, { item: 1 });
});

// a named NEG ask ("MI A KESZ"): two table cells sharing the IDENTICAL text -- the
// stored-XML side's ordinal must still pick the RIGHT cell, never the first one it happens to find.
test('resolveAnchorBlockPosition: a duplicate-text pair INSIDE A TABLE resolves EACH anchor to its OWN cell via the shared ordinal convention (NEG ask)', () => {
  const blocks = [{ kind: 'table', rows: [['dup-cell-token', 'other'], ['dup-cell-token', 'yet another']] }];
  const first = mod.resolveAnchorBlockPosition({ paragraphText: 'dup-cell-token', ordinalAmongSameText: 0, totalOccurrencesOfText: 2, container: 'table-cell' }, blocks);
  const second = mod.resolveAnchorBlockPosition({ paragraphText: 'dup-cell-token', ordinalAmongSameText: 1, totalOccurrencesOfText: 2, container: 'table-cell' }, blocks);
  assert.equal(first.resolution, 'resolved');
  assert.equal(second.resolution, 'resolved');
  assert.deepEqual(first.anchorSubPosition, { row: 0, col: 0 });
  assert.deepEqual(second.anchorSubPosition, { row: 1, col: 0 });
});

test('resolveAnchorBlockPosition: a duplicate-text pair INSIDE A LIST resolves EACH anchor to its OWN item via the shared ordinal convention (the SAME ask, list side)', () => {
  const blocks = [{ kind: 'list', ordered: false, items: ['dup-item-token', 'middle', 'dup-item-token'] }];
  const first = mod.resolveAnchorBlockPosition({ paragraphText: 'dup-item-token', ordinalAmongSameText: 0, totalOccurrencesOfText: 2, container: 'list-item' }, blocks);
  const second = mod.resolveAnchorBlockPosition({ paragraphText: 'dup-item-token', ordinalAmongSameText: 1, totalOccurrencesOfText: 2, container: 'list-item' }, blocks);
  assert.deepEqual(first.anchorSubPosition, { item: 0 });
  assert.deepEqual(second.anchorSubPosition, { item: 2 });
});

// ---- GH #484 U7: charOffsetEndInParagraph + resolveCommentAnchors ---------------------

test('storedCommentAnchors: charOffsetEndInParagraph is measured when both markers sit in the SAME paragraph', () => {
  const p = `<w:p>${run('before ')}${commentStart('1')}${run('anchored')}${commentEnd('1')}${run(' after')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['1'], 'body');
  assert.equal(a.charOffsetInParagraph, 'before '.length);
  assert.equal(a.charOffsetEndInParagraph, 'before anchored'.length);
});

test('storedCommentAnchors: charOffsetEndInParagraph is null when the end marker is missing (malformed pair), never a guess from anchorText length', () => {
  const p = `<w:p>${commentStart('1')}${run('hello')}</w:p>`; // no commentEnd at all
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['1'], 'body');
  assert.equal(a.charOffsetInParagraph, 0);
  assert.equal(a.charOffsetEndInParagraph, null);
  assert.equal(a.container, 'body', 'the START marker is still validly enclosed -- only the END measurement is a gap');
});

test('storedCommentAnchors: charOffsetEndInParagraph is null when the end marker falls in a DIFFERENT paragraph than the start (cross-paragraph anchor)', () => {
  const p1 = `<w:p>${commentStart('1')}${run('first para')}</w:p>`;
  const p2 = `<w:p>${run('second para')}${commentEnd('1')}</w:p>`;
  const xml = `<w:document><w:body>${p1}${p2}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['1'], 'body');
  assert.equal(a.container, 'body');
  assert.equal(a.paragraphText, 'first para', 'the join is still keyed off the START paragraph');
  assert.equal(a.charOffsetEndInParagraph, null);
});

test('storedCommentAnchors: charOffsetEndInParagraph is null for an end marker BEFORE the start marker (malformed, never a negative length)', () => {
  const p = `<w:p>${commentEnd('1')}${run('hello')}${commentStart('1')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const [a] = mod.storedCommentAnchors(xml, ['1'], 'body');
  assert.equal(a.charOffsetEndInParagraph, null);
});

test('resolveCommentAnchors: a resolved anchor gets the full object shape, every OTHER comment field passed through unchanged', () => {
  const p = `<w:p>${commentStart('c1')}${run('anchored text')}${commentEnd('c1')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const blocks = [{ kind: 'paragraph', text: 'anchored text' }];
  const comments = [{ id: 'c1', text: 'a remark', author: 'Jane', userId: 'u1', timeUtc: 123, quote: 'anchored', resolved: false, replies: [] }];
  const [row] = mod.resolveCommentAnchors(xml, comments, blocks);
  assert.equal(row.text, 'a remark');
  assert.equal(row.author, 'Jane');
  assert.equal(row.userId, 'u1');
  assert.equal(row.timeUtc, 123);
  assert.equal(row.quote, 'anchored');
  assert.equal(row.resolved, false);
  assert.deepEqual(row.replies, []);
  assert.deepEqual(row.anchor, { source: 'stored-package', blockIndex: 0, subPosition: null, charStart: 0, charEnd: 'anchored text'.length, text: 'anchored text' });
});

test('resolveCommentAnchors: a table-cell anchor carries its {row,col} subPosition end to end', () => {
  const cellPara = `<w:p>${commentStart('c1')}${run('cell text')}${commentEnd('c1')}</w:p>`;
  const xml = `<w:document><w:body><w:tbl><w:tr><w:tc>${cellPara}</w:tc></w:tr></w:tbl></w:body></w:document>`;
  const blocks = [{ kind: 'table', rows: [['cell text', 'other']] }];
  const [row] = mod.resolveCommentAnchors(xml, [{ id: 'c1' }], blocks);
  assert.equal(row.anchor.blockIndex, 0);
  assert.deepEqual(row.anchor.subPosition, { row: 0, col: 0 });
});

test('resolveCommentAnchors: no enclosing paragraph -> the bare CONTAINER_GAP string, never an object with null fields', () => {
  const xml = `<w:document><w:body>${commentStart('c1')}${commentEnd('c1')}</w:body></w:document>`;
  const [row] = mod.resolveCommentAnchors(xml, [{ id: 'c1' }], [{ kind: 'paragraph', text: 'irrelevant' }]);
  assert.equal(row.anchor, mod.CONTAINER_GAP);
});

test('resolveCommentAnchors: a cross-paragraph end marker -> the bare ANCHOR_SPAN_GAP string, never a half-filled object', () => {
  const p1 = `<w:p>${commentStart('c1')}${run('first para')}</w:p>`;
  const p2 = `<w:p>${run('second para')}${commentEnd('c1')}</w:p>`;
  const xml = `<w:document><w:body>${p1}${p2}</w:body></w:document>`;
  const blocks = [{ kind: 'paragraph', text: 'first para' }, { kind: 'paragraph', text: 'second para' }];
  const [row] = mod.resolveCommentAnchors(xml, [{ id: 'c1' }], blocks);
  assert.equal(row.anchor, mod.ANCHOR_SPAN_GAP);
});

test('resolveCommentAnchors: the stored-XML side and the blocks side disagreeing on occurrence count -> the bare ANCHOR_AMBIGUOUS string', () => {
  const p1 = `<w:p>${commentStart('c1')}${run('dup text')}${commentEnd('c1')}</w:p>`;
  const p2 = plainPara('dup text'); // a SECOND paragraph, same text, no comment on it
  const xml = `<w:document><w:body>${p1}${p2}</w:body></w:document>`;
  // the blocks side only carries ONE 'dup text' block -- a mismatch against the XML side's own count of 2
  const blocks = [{ kind: 'paragraph', text: 'dup text' }];
  const [row] = mod.resolveCommentAnchors(xml, [{ id: 'c1' }], blocks);
  assert.equal(row.anchor, mod.ANCHOR_AMBIGUOUS);
});

test('resolveCommentAnchors: an id present in `comments` but absent from the stored XML altogether is the named CONTAINER_GAP, never a thrown error', () => {
  const xml = `<w:document><w:body>${plainPara('no comments here')}</w:body></w:document>`;
  const [row] = mod.resolveCommentAnchors(xml, [{ id: 'ghost-id' }], [{ kind: 'paragraph', text: 'no comments here' }]);
  assert.equal(row.anchor, mod.CONTAINER_GAP);
});

test('resolveCommentAnchors: an empty comments list returns an empty (frozen) array, never throws', () => {
  const xml = `<w:document><w:body>${plainPara('x')}</w:body></w:document>`;
  const result = mod.resolveCommentAnchors(xml, [], []);
  assert.deepEqual(result, []);
  assert.throws(() => { result.push({}); }, TypeError, 'frozen, matching every other list this module returns');
});

test('resolveCommentAnchors: two DIFFERENT comments each resolve to their OWN anchor independently (no cross-talk)', () => {
  const p1 = `<w:p>${commentStart('a')}${run('alpha')}${commentEnd('a')}</w:p>`;
  const p2 = `<w:p>${commentStart('b')}${run('beta')}${commentEnd('b')}</w:p>`;
  const xml = `<w:document><w:body>${p1}${p2}</w:body></w:document>`;
  const blocks = [{ kind: 'paragraph', text: 'alpha' }, { kind: 'paragraph', text: 'beta' }];
  const [ra, rb] = mod.resolveCommentAnchors(xml, [{ id: 'a' }, { id: 'b' }], blocks);
  assert.equal(ra.anchor.blockIndex, 0);
  assert.equal(ra.anchor.text, 'alpha');
  assert.equal(rb.anchor.blockIndex, 1);
  assert.equal(rb.anchor.text, 'beta');
});

// ---- GH #484 U7d: mapToStoredCommentIds / resolveLiveCommentAnchors (live-engine id != stored w:id) ----

const commentsXml = entries => `<w:comments>${entries.map(e => `<w:comment w:id="${e.id}"${e.author ? ` w:author="${e.author}"` : ''}><w:p><w:r><w:t>${e.text}</w:t></w:r></w:p></w:comment>`).join('')}</w:comments>`;

test('storedCommentsIndex: reads id/author/text per stored comment; a missing w:author is null, never coerced to an empty string', () => {
  const xml = `<w:comments><w:comment w:id="7" w:author="Ann"><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:comment><w:comment w:id="8"><w:p><w:r><w:t>no author</w:t></w:r></w:p></w:comment></w:comments>`;
  assert.deepEqual(mod.storedCommentsIndex(xml), [{ id: '7', author: 'Ann', text: 'hello' }, { id: '8', author: null, text: 'no author' }]);
});

test('mapToStoredCommentIds: a unique text+author match maps to the stored id, not the row\'s own (live-engine) id', () => {
  const xml = commentsXml([{ id: 'stored-9', author: 'Ann', text: 'a note' }]);
  const [m] = mod.mapToStoredCommentIds(xml, [{ id: 'live-123', text: 'a note', author: 'Ann' }]);
  assert.deepEqual(m, { storedId: 'stored-9', mapGap: null });
});

test('mapToStoredCommentIds: no stored comment shares the row\'s text+author -> NO_STORED_MATCH_GAP, never a guess', () => {
  const xml = commentsXml([{ id: 'stored-9', author: 'Ann', text: 'something else' }]);
  const [m] = mod.mapToStoredCommentIds(xml, [{ id: 'live-123', text: 'a note', author: 'Ann' }]);
  assert.deepEqual(m, { storedId: null, mapGap: mod.NO_STORED_MATCH_GAP });
});

test('mapToStoredCommentIds: TWO stored comments share the same text+author -> AMBIGUOUS_STORED_MATCH_GAP, never a pick', () => {
  const xml = commentsXml([{ id: 'stored-1', author: 'Ann', text: 'dup' }, { id: 'stored-2', author: 'Ann', text: 'dup' }]);
  const [m] = mod.mapToStoredCommentIds(xml, [{ id: 'live-123', text: 'dup', author: 'Ann' }]);
  assert.deepEqual(m, { storedId: null, mapGap: mod.AMBIGUOUS_STORED_MATCH_GAP });
});

test('mapToStoredCommentIds: a null/missing commentsXml names NO_STORED_COMMENTS_PART_GAP for every row, never throws', () => {
  assert.deepEqual(mod.mapToStoredCommentIds(null, [{ id: 'a', text: 'x' }, { id: 'b', text: 'y' }]), [{ storedId: null, mapGap: mod.NO_STORED_COMMENTS_PART_GAP }, { storedId: null, mapGap: mod.NO_STORED_COMMENTS_PART_GAP }]);
});

test('resolveLiveCommentAnchors: POS -- the live-engine id differs from the stored w:id, and the mapping still resolves the anchor; the ORIGINAL (live-engine) id is kept on the row', () => {
  const p = `<w:p>${commentStart('stored-9')}${run('anchored text')}${commentEnd('stored-9')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const cXml = commentsXml([{ id: 'stored-9', author: 'Ann', text: 'a note' }]);
  const blocks = [{ kind: 'paragraph', text: 'anchored text' }];
  const comments = [{ id: 'live-123', text: 'a note', author: 'Ann' }];
  const [row] = mod.resolveLiveCommentAnchors(xml, cXml, comments, blocks);
  assert.equal(row.id, 'live-123', 'the caller never asked for the stored id back');
  assert.deepEqual(row.anchor, { source: 'stored-package', blockIndex: 0, subPosition: null, charStart: 0, charEnd: 'anchored text'.length, text: 'anchored text' });
});

test('resolveLiveCommentAnchors: NEG -- two stored comments share the row\'s text+author (duplicate) -> the named AMBIGUOUS_STORED_MATCH_GAP, never CONTAINER_GAP (which would misreport a mapping failure as a paragraph-anchoring one)', () => {
  const p = `<w:p>${commentStart('stored-1')}${run('anchored text')}${commentEnd('stored-1')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const cXml = commentsXml([{ id: 'stored-1', author: 'Ann', text: 'dup' }, { id: 'stored-2', author: 'Ann', text: 'dup' }]);
  const comments = [{ id: 'live-123', text: 'dup', author: 'Ann' }];
  const [row] = mod.resolveLiveCommentAnchors(xml, cXml, comments, [{ kind: 'paragraph', text: 'anchored text' }]);
  assert.equal(row.anchor, mod.AMBIGUOUS_STORED_MATCH_GAP);
  assert.equal(row.id, 'live-123');
});

test('resolveLiveCommentAnchors: NEG -- word/comments.xml itself is missing -> every row gets NO_STORED_COMMENTS_PART_GAP, never CONTAINER_GAP', () => {
  const p = `<w:p>${commentStart('stored-9')}${run('anchored text')}${commentEnd('stored-9')}</w:p>`;
  const xml = `<w:document><w:body>${p}</w:body></w:document>`;
  const comments = [{ id: 'live-123', text: 'a note', author: 'Ann' }];
  const [row] = mod.resolveLiveCommentAnchors(xml, null, comments, [{ kind: 'paragraph', text: 'anchored text' }]);
  assert.equal(row.anchor, mod.NO_STORED_COMMENTS_PART_GAP);
});

test('resolveLiveCommentAnchors: a row that genuinely has no enclosing paragraph (mapping succeeded, the stored anchor itself is bare) still reports CONTAINER_GAP, not a mapping gap', () => {
  const xml = `<w:document><w:body>${commentStart('stored-9')}${commentEnd('stored-9')}</w:body></w:document>`;
  const cXml = commentsXml([{ id: 'stored-9', author: 'Ann', text: 'a note' }]);
  const comments = [{ id: 'live-123', text: 'a note', author: 'Ann' }];
  const [row] = mod.resolveLiveCommentAnchors(xml, cXml, comments, [{ kind: 'paragraph', text: 'irrelevant' }]);
  assert.equal(row.anchor, mod.CONTAINER_GAP);
});
