'use strict';

/**
 * GH #484 U7/U7d: read-tools.cjs's own `readOnce`, `read_comments` branch -- the handler-level
 * wiring that calls `comment-anchor-xml.cjs`'s `resolveLiveCommentAnchors` on the stored package,
 * the SAME stored-read-unavailable / reconcile / named-gap shape #483's U4 (read_formatting's
 * noProofRead) already established. `comment-anchor-xml.cjs`'s own pure-function tests
 * (test/static/docx-comment-anchor-xml.test.cjs) cover the resolution logic itself; these tests
 * cover the WIRING: package-fetch failure modes, multi-comment id pairing, and the `complete`
 * flag now reacting to a per-comment anchor gap (GH #484 U7 also removed the old `anchor`
 * exemption in `commentsOfDocument`, since `anchor` can now genuinely resolve).
 *
 * GH #484 U7d: `fakeDriver`'s rows carry the LIVE-ENGINE id (what `doc.GetAllComments()` actually
 * returns) -- every fixture here now ALSO bundles `word/comments.xml` (`zipWithParts`, built
 * FROM the same rows passed to `fakeDriver`, so the two never drift apart), since
 * `resolveLiveCommentAnchors` needs it to map that id to the stored one before anchoring.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

// the SAME hand-rolled STORED zip pattern test/static/docx-core-xml.test.cjs and
// test/static/docx-gh483-u4-noproof-dropped-warning.test.cjs already use (one entry each), now
// multi-entry (GH #484 U7d: word/document.xml AND word/comments.xml both needed) -- never a
// second zip-reading implementation.
function minimalStoredZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (const { name, data } of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(0, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    const localEntry = Buffer.concat([local, nameBuf, data]);
    localParts.push(localEntry);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(0, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centralParts.push(Buffer.concat([central, nameBuf]));
    offset += localEntry.length;
  }
  const localBuf = Buffer.concat(localParts);
  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(localBuf.length, 16);
  return Buffer.concat([localBuf, centralBuf, eocd]);
}

const run = text => `<w:r><w:t>${text}</w:t></w:r>`;
const commentStart = id => `<w:commentRangeStart w:id="${id}"/>`;
const commentEnd = id => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
// GH #484 U7d: `word/comments.xml`, one `<w:comment w:id w:author>` per `comments` row this test's
// own `fakeDriver` rows already carry -- `rows` is the SAME array passed to `fakeDriver`, so the
// id<->text/author pairing this builds always matches what `resolveLiveCommentAnchors` needs,
// without a second, independently-typed-out fixture to drift from the first.
const commentsXmlFor = rows => `<w:comments>${rows.map(r => `<w:comment w:id="${r.id}" w:author="${r.author}"><w:p><w:r><w:t>${r.text}</w:t></w:r></w:p></w:comment>`).join('')}</w:comments>`;
const zipWithParts = (documentXml, commentRows) => minimalStoredZip([
  { name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') },
  { name: 'word/comments.xml', data: Buffer.from(commentsXmlFor(commentRows), 'utf8') },
]);
const zipWithDocumentXmlOnly = documentXml => minimalStoredZip([{ name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') }]);

// a minimal driver whose readLive() returns the SAME {ok, payload} shape docx-driver.cjs's own
// readLive does -- html non-empty (parseBlocks needs it), paragraphs an array (propertyRead),
// document.comments the RAW (pre-normalizeInventory) comment rows.
function fakeDriver(comments, htmlBlocks) {
  return {
    readLive: async () => ({
      ok: true,
      payload: {
        html: htmlBlocks || '<p>anchored text</p>',
        paragraphs: [],
        document: { comments },
      },
    }),
  };
}

function v(operation, fileId = 'f1') {
  return { operation, fileId, args: {} };
}

test('readOnce/read_comments: a resolved anchor replaces the bare gap with the full object; comment fields otherwise unaffected', async () => {
  const xml = `<w:document><w:body><w:p>${commentStart('1')}${run('anchored text')}${commentEnd('1')}</w:p></w:body></w:document>`;
  const rows = [{ id: '1', text: 'a remark', author: 'Jane', userId: 'u1', timeUtc: 5, quote: 'anchored', solved: false, replies: [] }];
  const src = { readPackage: async () => ({ ok: true, bytes: zipWithParts(xml, rows) }) };
  const driver = fakeDriver(rows);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  assert.equal(r.ok, true);
  const [row] = r.result.comments;
  assert.equal(row.text, 'a remark');
  assert.equal(row.author, 'Jane');
  assert.deepEqual(row.anchor, { source: 'stored-package', blockIndex: 0, subPosition: null, charStart: 0, charEnd: 'anchored text'.length, text: 'anchored text' });
  assert.equal(r.result.complete, true, 'a fully resolved anchor does not degrade completeness');
});

test('readOnce/read_comments: no corePropertiesSource configured -> every comment gets a named stored-read-unavailable gap, never a crash', async () => {
  const driver = fakeDriver([{ id: '1', text: 'x', author: 'a', userId: 'u', timeUtc: 1, quote: 'q', solved: false, replies: [] }]);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', null);
  assert.equal(r.ok, true);
  const [row] = r.result.comments;
  assert.equal(row.anchor, 'UNOBSERVABLE:stored-read-unavailable:no broker package source configured');
  assert.equal(r.result.complete, false);
});

test('readOnce/read_comments: readPackage returns ok:false -> a named gap carrying the broker detail, never a thrown error', async () => {
  const src = { readPackage: async () => ({ ok: false, detail: 'denied' }) };
  const driver = fakeDriver([{ id: '1', text: 'x', author: 'a', userId: 'u', timeUtc: 1, quote: 'q', solved: false, replies: [] }]);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  assert.equal(r.ok, true);
  assert.equal(r.result.comments[0].anchor, 'UNOBSERVABLE:stored-read-unavailable:denied');
});

test('readOnce/read_comments: readPackage throws -> caught, a named gap, never propagates', async () => {
  const src = { readPackage: async () => { throw new Error('broker down'); } };
  const driver = fakeDriver([{ id: '1', text: 'x', author: 'a', userId: 'u', timeUtc: 1, quote: 'q', solved: false, replies: [] }]);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  assert.equal(r.ok, true);
  assert.equal(r.result.comments[0].anchor, 'UNOBSERVABLE:stored-read-unavailable:broker threw: broker down');
});

test('readOnce/read_comments: word/document.xml missing from the stored package -> a named gap naming exactly that', async () => {
  const src = { readPackage: async () => ({ ok: true, bytes: minimalStoredZip([{ name: 'docProps/core.xml', data: Buffer.from('<x/>') }]) }) };
  const driver = fakeDriver([{ id: '1', text: 'x', author: 'a', userId: 'u', timeUtc: 1, quote: 'q', solved: false, replies: [] }]);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  assert.equal(r.result.comments[0].anchor, 'UNOBSERVABLE:stored-read-unavailable:word/document.xml missing or unreadable in the stored package');
});

test('readOnce/read_comments: word/comments.xml missing from the stored package (GH #484 U7d) -> the named NO_STORED_COMMENTS_PART_GAP, never stored-read-unavailable and never CONTAINER_GAP (the whole read did not fail; only the id<->text mapping had nothing to map through)', async () => {
  const xml = `<w:document><w:body><w:p>${commentStart('1')}${run('anchored text')}${commentEnd('1')}</w:p></w:body></w:document>`;
  const src = { readPackage: async () => ({ ok: true, bytes: zipWithDocumentXmlOnly(xml) }) }; // word/document.xml ONLY, no comments.xml
  const driver = fakeDriver([{ id: '1', text: 'a remark', author: 'Jane', userId: 'u1', timeUtc: 5, quote: 'anchored', solved: false, replies: [] }]);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  assert.equal(r.ok, true);
  assert.equal(r.result.comments[0].anchor, 'UNOBSERVABLE:no-stored-comments-part');
  assert.equal(r.result.complete, false);
});

test('readOnce/read_comments: zero comments -> readPackage is never called at all (no package fetch for nothing to anchor)', async () => {
  let called = false;
  const src = { readPackage: async () => { called = true; return { ok: true, bytes: zipWithDocumentXmlOnly('<w:document/>') }; } };
  const driver = fakeDriver([]);
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  assert.equal(r.ok, true);
  assert.deepEqual(r.result.comments, []);
  assert.equal(called, false);
});

test('readOnce/read_comments: TWO comments pair to their OWN anchor independently, no cross-talk', async () => {
  const xml = `<w:document><w:body>`
    + `<w:p>${commentStart('a')}${run('alpha')}${commentEnd('a')}</w:p>`
    + `<w:p>${commentStart('b')}${run('beta')}${commentEnd('b')}</w:p>`
    + `</w:body></w:document>`;
  const rows = [{ id: 'a', text: 'first remark', author: 'x', userId: 'u', timeUtc: 1, quote: 'alpha', solved: false, replies: [] },
    { id: 'b', text: 'second remark', author: 'y', userId: 'u', timeUtc: 2, quote: 'beta', solved: true, replies: [] }];
  const src = { readPackage: async () => ({ ok: true, bytes: zipWithParts(xml, rows) }) };
  const driver = fakeDriver(rows, '<p>alpha</p><p>beta</p>');
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  const [ra, rb] = r.result.comments;
  assert.equal(ra.text, 'first remark');
  assert.equal(ra.anchor.text, 'alpha');
  assert.equal(rb.text, 'second remark');
  assert.equal(rb.anchor.text, 'beta');
  assert.notEqual(ra.anchor.blockIndex, rb.anchor.blockIndex, 'the two comments must not resolve to the same block');
});

test('readOnce/read_comments: a per-comment ambiguous anchor (no enclosing paragraph) degrades `complete` to false while the OTHER comment stays resolved', async () => {
  const xml = `<w:document><w:body>`
    + `<w:p>${commentStart('a')}${run('alpha')}${commentEnd('a')}</w:p>`
    + `${commentStart('b')}${commentEnd('b')}` // no enclosing <w:p> at all
    + `</w:body></w:document>`;
  const rows = [{ id: 'a', text: 'first', author: 'x', userId: 'u', timeUtc: 1, quote: 'alpha', solved: false, replies: [] },
    { id: 'b', text: 'second', author: 'y', userId: 'u', timeUtc: 2, quote: '', solved: false, replies: [] }];
  const src = { readPackage: async () => ({ ok: true, bytes: zipWithParts(xml, rows) }) };
  const driver = fakeDriver(rows, '<p>alpha</p>');
  const r = await readOnce(FORMATS.docx, driver, v('read_comments'), 'docx', src);
  const [ra, rb] = r.result.comments;
  assert.equal(ra.anchor.text, 'alpha');
  assert.equal(rb.anchor, 'UNOBSERVABLE:no-enclosing-paragraph');
  assert.equal(r.result.complete, false, 'GH #484 U7: anchor is no longer exempted from the completeness check');
});

test('readOnce/read_comments: an operation OTHER than read_comments never touches the comments-anchor branch at all (regression guard)', async () => {
  // read_formatting should be completely unaffected by this unit -- the branch condition must
  // gate strictly on v.operation === 'read_comments'.
  let called = false;
  const src = {
    readPackage: async () => {
      called = true;
      return { ok: true, bytes: zipWithDocumentXmlOnly('<w:document><w:body><w:p><w:r><w:rPr/><w:t>x</w:t></w:r></w:p></w:body></w:document>') };
    },
  };
  const driver = { readLive: async () => ({ ok: true, payload: { html: '<p>x</p>', paragraphs: [], document: {} } }) };
  const r = await readOnce(FORMATS.docx, driver, v('read_formatting'), 'docx', src);
  assert.equal(r.ok, true);
  assert.equal(called, true, 'read_formatting still calls readPackage for its OWN noProofRead -- this assertion documents that read_comments did not SUPPRESS that call');
  assert.equal(typeof r.result.comments, 'undefined', 'read_formatting never projects a comments field at all');
});
