'use strict';

/**
 * GH #485 U2: offline tests for src/adapters/docx/linked-image-relations.cjs -- the pure
 * rels-part parse + central-directory existence check that read-tools.cjs/docx-write-tools.cjs's
 * own package-level reads build on (the SAME "parse is pure, fetch is server-layer" split
 * docx-core-xml.test.cjs already exercises for core-xml.cjs).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { IMAGE_RELATIONSHIP_TYPE, imageRelationships, resolveMediaPartName, zipEntryExists, blipRelationshipIds, zipEntryNames, partRelsPath } = require('../../src/adapters/docx/linked-image-relations.cjs');

const IMG_TYPE = IMAGE_RELATIONSHIP_TYPE;
const OTHER_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

// ---- imageRelationships ------------------------------------------------------------------------

test('imageRelationships: one external image relationship -> external:true, target carried verbatim', () => {
  const rels = `<?xml version="1.0"?><Relationships><Relationship Id="rId5" Type="${IMG_TYPE}" Target="https://example.com/x.png" TargetMode="External"/></Relationships>`;
  assert.deepEqual(imageRelationships(rels), [{ id: 'rId5', target: 'https://example.com/x.png', external: true }]);
});

test('imageRelationships: one internal (embedded) image relationship -> external:false (no TargetMode attribute at all)', () => {
  const rels = `<Relationships><Relationship Id="rId3" Type="${IMG_TYPE}" Target="media/image1.png"/></Relationships>`;
  assert.deepEqual(imageRelationships(rels), [{ id: 'rId3', target: 'media/image1.png', external: false }]);
});

test('imageRelationships: a TargetMode value other than External is still internal (ECMA-376: only "External" means external)', () => {
  const rels = `<Relationships><Relationship Id="rId3" Type="${IMG_TYPE}" Target="media/image1.png" TargetMode="Internal"/></Relationships>`;
  assert.deepEqual(imageRelationships(rels), [{ id: 'rId3', target: 'media/image1.png', external: false }]);
});

test('imageRelationships: a non-image relationship (e.g. hyperlink) is never counted, mixed in with real image rels', () => {
  const rels = `<Relationships>` +
    `<Relationship Id="rId1" Type="${OTHER_TYPE}" Target="https://example.com/" TargetMode="External"/>` +
    `<Relationship Id="rId2" Type="${IMG_TYPE}" Target="media/image1.png"/>` +
    `</Relationships>`;
  assert.deepEqual(imageRelationships(rels), [{ id: 'rId2', target: 'media/image1.png', external: false }]);
});

test('imageRelationships: document order preserved across several image relationships', () => {
  const rels = `<Relationships>` +
    `<Relationship Id="rId1" Type="${IMG_TYPE}" Target="https://a.example/1.png" TargetMode="External"/>` +
    `<Relationship Id="rId2" Type="${IMG_TYPE}" Target="media/image1.png"/>` +
    `<Relationship Id="rId3" Type="${IMG_TYPE}" Target="https://a.example/2.png" TargetMode="External"/>` +
    `</Relationships>`;
  assert.deepEqual(imageRelationships(rels), [
    { id: 'rId1', target: 'https://a.example/1.png', external: true },
    { id: 'rId2', target: 'media/image1.png', external: false },
    { id: 'rId3', target: 'https://a.example/2.png', external: true },
  ]);
});

test('NEG. KONTROLL: imageRelationships on a rels part with no image relationship at all -> []', () => {
  const rels = `<Relationships><Relationship Id="rId1" Type="${OTHER_TYPE}" Target="https://example.com/" TargetMode="External"/></Relationships>`;
  assert.deepEqual(imageRelationships(rels), []);
});

test('imageRelationships: empty/null/malformed input never throws, always []', () => {
  assert.deepEqual(imageRelationships(''), []);
  assert.deepEqual(imageRelationships(null), []);
  assert.deepEqual(imageRelationships(undefined), []);
  assert.deepEqual(imageRelationships('not xml at all'), []);
});

test('imageRelationships: a relationship tag with no Id attribute is skipped, never a guessed id', () => {
  const rels = `<Relationships><Relationship Type="${IMG_TYPE}" Target="media/image1.png"/></Relationships>`;
  assert.deepEqual(imageRelationships(rels), []);
});

// ---- resolveMediaPartName -----------------------------------------------------------------------

test('resolveMediaPartName: a relative Target resolves against word/ (the rels part\'s own owning directory)', () => {
  assert.equal(resolveMediaPartName('media/image1.png'), 'word/media/image1.png');
});

test('resolveMediaPartName: a package-absolute Target (leading slash) is used as-is, no word/ prefix', () => {
  assert.equal(resolveMediaPartName('/word/media/image1.png'), 'word/media/image1.png');
});

test('resolveMediaPartName: non-string/empty input -> null, never a guessed path', () => {
  assert.equal(resolveMediaPartName(''), null);
  assert.equal(resolveMediaPartName(null), null);
  assert.equal(resolveMediaPartName(undefined), null);
  assert.equal(resolveMediaPartName(42), null);
});

// ---- zipEntryExists -------------------------------------------------------------------------

/** A minimal, hand-rolled multi-entry STORED (uncompressed) zip -- the SAME construction
 * docx-core-xml.test.cjs's own "STORED entry" test already uses, extended to several entries so
 * zipEntryExists can be checked against more than one name in the SAME central directory. */
function buildStoredZip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(0, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    const localEntry = Buffer.concat([local, nameBuf, data]);
    locals.push(localEntry);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(0, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([central, nameBuf]));
    offset += localEntry.length;
  }
  const localsBuf = Buffer.concat(locals);
  const centralsBuf = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralsBuf.length, 12);
  eocd.writeUInt32LE(localsBuf.length, 16);
  return Buffer.concat([localsBuf, centralsBuf, eocd]);
}

test('zipEntryExists: true for an entry actually in the central directory', () => {
  const zip = buildStoredZip([['word/media/image1.png', Buffer.from('fake-png-bytes')], ['word/document.xml', Buffer.from('<w:document/>')]]);
  assert.equal(zipEntryExists(zip, 'word/media/image1.png'), true);
  assert.equal(zipEntryExists(zip, 'word/document.xml'), true);
});

test('NEG. KONTROLL: zipEntryExists false for a name genuinely absent from the central directory', () => {
  const zip = buildStoredZip([['word/document.xml', Buffer.from('<w:document/>')]]);
  assert.equal(zipEntryExists(zip, 'word/media/image1.png'), false);
  assert.equal(zipEntryExists(zip, 'word/media/does-not-exist.png'), false);
});

test('zipEntryExists: malformed/too-short/non-zip input returns false, never throws', () => {
  assert.equal(zipEntryExists(Buffer.from('not a zip'), 'word/document.xml'), false);
  assert.equal(zipEntryExists(Buffer.alloc(10), 'word/document.xml'), false);
  assert.equal(zipEntryExists(null, 'word/document.xml'), false);
  assert.equal(zipEntryExists(undefined, 'word/document.xml'), false);
});

test('zipEntryExists: never reads/decompresses the entry\'s own bytes -- a STORED entry with content that is not valid anything still exists', () => {
  // the whole point of this function: it never needs to interpret the entry's own bytes, so an
  // entry whose "content" is garbage (not even valid for its own declared type) still reports true
  const zip = buildStoredZip([['word/media/image1.png', Buffer.from([0x00, 0x01, 0x02, 0xff, 0xfe])]]);
  assert.equal(zipEntryExists(zip, 'word/media/image1.png'), true);
});

// ---- blipRelationshipIds (U2d) -------------------------------------------------------------

test('blipRelationshipIds: one r:embed blip -> one rId', () => {
  const xml = '<w:document><w:body><w:p><w:r><w:drawing><a:blip r:embed="rId4"/></w:drawing></w:r></w:p></w:body></w:document>';
  assert.deepEqual(blipRelationshipIds(xml), ['rId4']);
});

test('blipRelationshipIds: one r:link blip -> one rId (both attribute forms match)', () => {
  const xml = '<w:document><w:body><w:p><w:r><w:drawing><a:blip r:link="rId7"/></w:drawing></w:r></w:p></w:body></w:document>';
  assert.deepEqual(blipRelationshipIds(xml), ['rId7']);
});

test('blipRelationshipIds: THREE blips referencing the SAME rId -> three entries, WITH duplicates (the caller counts images, not distinct ids)', () => {
  const xml = '<a:blip r:embed="rId9"/><a:blip r:embed="rId9"/><a:blip r:embed="rId9"/>';
  assert.deepEqual(blipRelationshipIds(xml), ['rId9', 'rId9', 'rId9']);
});

test('blipRelationshipIds: mixed r:embed/r:link blips, document order preserved', () => {
  const xml = '<a:blip r:embed="rId1"/><a:blip r:link="rId2"/><a:blip r:embed="rId1"/>';
  assert.deepEqual(blipRelationshipIds(xml), ['rId1', 'rId2', 'rId1']);
});

test('NEG. KONTROLL: blipRelationshipIds on XML with no blip at all -> []', () => {
  assert.deepEqual(blipRelationshipIds('<w:document><w:body><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:body></w:document>'), []);
});

test('blipRelationshipIds: empty/null/malformed input never throws, always []', () => {
  assert.deepEqual(blipRelationshipIds(''), []);
  assert.deepEqual(blipRelationshipIds(null), []);
  assert.deepEqual(blipRelationshipIds(undefined), []);
  assert.deepEqual(blipRelationshipIds('not xml at all'), []);
});

test('blipRelationshipIds: a blip tag with neither r:embed nor r:link is skipped, never a guessed id', () => {
  assert.deepEqual(blipRelationshipIds('<a:blip cstate="print"/>'), []);
});

// ---- zipEntryNames (U2d) --------------------------------------------------------------------

test('zipEntryNames: lists every entry in the central directory, in order', () => {
  const zip = buildStoredZip([['word/document.xml', Buffer.from('<w:document/>')], ['word/header1.xml', Buffer.from('<w:hdr/>')], ['word/footer1.xml', Buffer.from('<w:ftr/>')]]);
  assert.deepEqual(zipEntryNames(zip), ['word/document.xml', 'word/header1.xml', 'word/footer1.xml']);
});

test('NEG. KONTROLL: zipEntryNames on a single-entry zip -> one name', () => {
  const zip = buildStoredZip([['word/document.xml', Buffer.from('<w:document/>')]]);
  assert.deepEqual(zipEntryNames(zip), ['word/document.xml']);
});

test('zipEntryNames: malformed/too-short/non-zip input returns [], never throws', () => {
  assert.deepEqual(zipEntryNames(Buffer.from('not a zip')), []);
  assert.deepEqual(zipEntryNames(Buffer.alloc(10)), []);
  assert.deepEqual(zipEntryNames(null), []);
  assert.deepEqual(zipEntryNames(undefined), []);
});

// ---- partRelsPath (U2d) ---------------------------------------------------------------------

test('partRelsPath: word/document.xml -> word/_rels/document.xml.rels', () => {
  assert.equal(partRelsPath('word/document.xml'), 'word/_rels/document.xml.rels');
});

test('partRelsPath: a header/footer part resolves to its OWN sibling rels file, a separate id-namespace from document.xml', () => {
  assert.equal(partRelsPath('word/header1.xml'), 'word/_rels/header1.xml.rels');
  assert.equal(partRelsPath('word/footer2.xml'), 'word/_rels/footer2.xml.rels');
});

test('NEG. KONTROLL: partRelsPath on a name with no "/" at all -> null, never a guessed path', () => {
  assert.equal(partRelsPath('document.xml'), null);
  assert.equal(partRelsPath(''), null);
  assert.equal(partRelsPath(null), null);
  assert.equal(partRelsPath(undefined), null);
});
