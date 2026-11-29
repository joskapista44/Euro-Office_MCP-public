'use strict';

/**
 * GH #485 U2b: countDocxPrewriteCensus merges
 * countStoredNoProofMarks's (GH #483 U4) own pre-write fetch and countExternalImageRelationships's
 * (GH #485 U2) own pre-write fetch into ONE corePropertiesSource.readPackage() call per docx write.
 * The two original, already-reviewed functions are untouched (own tests in
 * docx-gh483-u4-noproof-dropped-warning.test.cjs / docx-gh485-u2-linked-image-loss.test.cjs stay
 * valid); this file checks the merged path and the two extracted pure counters it shares with them.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const {
  noProofMarksInPackageBytes, externalImageRelationshipCountInPackageBytes, countDocxPrewriteCensus,
  countStoredNoProofMarks, countExternalImageRelationships,
} = require('../../src/server/docx-write-tools.cjs');

function buildStoredZip(entries) {
  const locals = []; const centrals = []; let offset = 0;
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

const IMG_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const documentXmlWithNoProof = (...flags) => `<w:document><w:body>${flags.map(v => `<w:p><w:r><w:rPr>${v ? '<w:noProof/>' : ''}</w:rPr><w:t>x</w:t></w:r></w:p>`).join('')}</w:body></w:document>`;
const relsXmlExternal = (...ids) => `<Relationships>${ids.map(id => `<Relationship Id="${id}" Type="${IMG_TYPE}" Target="https://a.example/${id}.png" TargetMode="External"/>`).join('')}</Relationships>`;

// ---- the two extracted pure counters -----------------------------------------------------------

test('noProofMarksInPackageBytes: counts genuinely-ON marks, word/document.xml missing -> null', () => {
  const zip = buildStoredZip([['word/document.xml', Buffer.from(documentXmlWithNoProof(true, false, true), 'utf8')]]);
  assert.equal(noProofMarksInPackageBytes(zip), 2);
  assert.equal(noProofMarksInPackageBytes(buildStoredZip([['docProps/core.xml', Buffer.from('<x/>')]])), null);
});

test('externalImageRelationshipCountInPackageBytes: counts external image rels, missing rels part -> 0', () => {
  const zip = buildStoredZip([['word/_rels/document.xml.rels', Buffer.from(relsXmlExternal('rId1', 'rId2'), 'utf8')]]);
  assert.equal(externalImageRelationshipCountInPackageBytes(zip), 2);
  assert.equal(externalImageRelationshipCountInPackageBytes(buildStoredZip([['word/document.xml', Buffer.from('<w:document/>')]])), 0);
});

// GH #485 U2e: widened to cover every present header/footer
// part's OWN rels, summed with the document's own -- a linked image living ONLY in a header must
// not read as census:0.
test('externalImageRelationshipCountInPackageBytes (U2e): sums the document\'s own external rels WITH a header\'s own, a separate id-namespace', () => {
  const zip = buildStoredZip([
    ['word/_rels/document.xml.rels', Buffer.from(relsXmlExternal('rId1'), 'utf8')],
    ['word/header1.xml', Buffer.from('<w:hdr/>', 'utf8')],
    ['word/_rels/header1.xml.rels', Buffer.from(relsXmlExternal('rId1'), 'utf8')], // same id, different part
  ]);
  assert.equal(externalImageRelationshipCountInPackageBytes(zip), 2);
});

// ---- countDocxPrewriteCensus: ONE fetch, BOTH counts -------------------------------------------

test('countDocxPrewriteCensus: no corePropertiesSource -> both counts null, never throws', async () => {
  assert.deepEqual(await countDocxPrewriteCensus(null, 'f1'), { preNoProofCount: null, preExternalImageCount: null });
  assert.deepEqual(await countDocxPrewriteCensus(undefined, 'f1'), { preNoProofCount: null, preExternalImageCount: null });
});

test('countDocxPrewriteCensus: readPackage returns ok:false -> both counts null', async () => {
  const src = { readPackage: async () => ({ ok: false, detail: 'denied' }) };
  assert.deepEqual(await countDocxPrewriteCensus(src, 'f1'), { preNoProofCount: null, preExternalImageCount: null });
});

test('countDocxPrewriteCensus: readPackage throws -> both counts null, caught, never propagates', async () => {
  const src = { readPackage: async () => { throw new Error('broker down'); } };
  assert.deepEqual(await countDocxPrewriteCensus(src, 'f1'), { preNoProofCount: null, preExternalImageCount: null });
});

test('countDocxPrewriteCensus: ONE readPackage call produces BOTH counts, from the SAME bytes', async () => {
  const calls = [];
  const zip = buildStoredZip([
    ['word/document.xml', Buffer.from(documentXmlWithNoProof(true, true), 'utf8')],
    ['word/_rels/document.xml.rels', Buffer.from(relsXmlExternal('rId1'), 'utf8')],
  ]);
  const src = { readPackage: async fileId => { calls.push(fileId); return { ok: true, bytes: zip }; } };
  assert.deepEqual(await countDocxPrewriteCensus(src, 'f1'), { preNoProofCount: 2, preExternalImageCount: 1 });
  assert.deepEqual(calls, ['f1'], 'exactly one readPackage call for both counts');
});

test('countDocxPrewriteCensus: a document with neither noProof marks nor external images -> {0, 0}, not null (the read itself succeeded)', async () => {
  const zip = buildStoredZip([['word/document.xml', Buffer.from('<w:document><w:body><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:body></w:document>', 'utf8')]]);
  const src = { readPackage: async () => ({ ok: true, bytes: zip }) };
  assert.deepEqual(await countDocxPrewriteCensus(src, 'f1'), { preNoProofCount: 0, preExternalImageCount: 0 });
});

// ---- the two ORIGINAL, already-reviewed functions stay behaviourally identical -----------------

test('countStoredNoProofMarks and countExternalImageRelationships are untouched: same inputs, same outputs as before the merge', async () => {
  const zip = buildStoredZip([
    ['word/document.xml', Buffer.from(documentXmlWithNoProof(true, false), 'utf8')],
    ['word/_rels/document.xml.rels', Buffer.from(relsXmlExternal('rId1', 'rId2'), 'utf8')],
  ]);
  const src = { readPackage: async () => ({ ok: true, bytes: zip }) };
  assert.equal(await countStoredNoProofMarks(src, 'f1'), 1);
  assert.equal(await countExternalImageRelationships(src, 'f1'), 2);
});
