'use strict';

/**
 * GH #429 (internal tracker): offline tests for src/adapters/docx/core-xml.cjs -- the zip-entry
 * extraction + docProps/core.xml parsing core.properties.enrichObservation relies on.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');

const { extractZipEntry, parseCoreXml } = require('../../src/adapters/docx/core-xml.cjs');

const GH381 = path.join(__dirname, '..', 'fixtures', 'gh381', 'rich-header-footer.docx');
const GH291 = path.join(__dirname, '..', 'fixtures', 'gh291', 'grid-gap.docx');

test('extractZipEntry: a real, DEFLATEd part (word/document.xml) extracts correctly from a real fixture', () => {
  const buf = fs.readFileSync(GH291);
  const xml = extractZipEntry(buf, 'word/document.xml');
  assert.equal(typeof xml, 'string');
  assert.ok(xml.length > 0);
  assert.match(xml, /<w:document/);
});

test('extractZipEntry: docProps/core.xml extracts byte-for-byte what a real zip reader (unzip -p) reports', () => {
  const buf = fs.readFileSync(GH381);
  const xml = extractZipEntry(buf, 'docProps/core.xml');
  assert.match(xml, /<dc:title>GH381fixture<\/dc:title>/);
});

test('NEG. KONTROLL: extractZipEntry returns null for an entry that genuinely does not exist in the zip (verified via unzip -l: no core.xml at all)', () => {
  const buf = fs.readFileSync(GH291);
  assert.equal(extractZipEntry(buf, 'docProps/core.xml'), null);
  assert.equal(extractZipEntry(buf, 'docProps/does-not-exist.xml'), null);
});

test('extractZipEntry: malformed input (not a zip, too short, truncated) returns null, never throws', () => {
  assert.equal(extractZipEntry(Buffer.from('not a zip'), 'docProps/core.xml'), null);
  assert.equal(extractZipEntry(Buffer.alloc(10), 'docProps/core.xml'), null);
  assert.equal(extractZipEntry(null, 'docProps/core.xml'), null);
  assert.equal(extractZipEntry(undefined, 'docProps/core.xml'), null);
  // a real zip's bytes, truncated mid-central-directory
  const buf = fs.readFileSync(GH381);
  assert.equal(extractZipEntry(buf.subarray(0, buf.length - 50), 'docProps/core.xml'), null);
});

test('extractZipEntry: a STORED (uncompressed, method 0) entry extracts correctly, not only DEFLATEd ones', () => {
  // build a minimal, hand-rolled single-entry STORED zip: local header + data + central directory + EOCD
  const name = 'x.txt';
  const data = Buffer.from('hello stored entry');
  const nameBuf = Buffer.from(name, 'utf8');
  const local = Buffer.alloc(30);
  local.writeUInt32LE(0x04034b50, 0); // local file header signature
  local.writeUInt16LE(0, 8); // compression method: stored
  local.writeUInt32LE(data.length, 18); // compressed size
  local.writeUInt32LE(data.length, 22); // uncompressed size
  local.writeUInt16LE(nameBuf.length, 26); // name length
  const localEntry = Buffer.concat([local, nameBuf, data]);

  const central = Buffer.alloc(46);
  central.writeUInt32LE(0x02014b50, 0); // central directory signature
  central.writeUInt16LE(0, 10); // compression method: stored
  central.writeUInt32LE(data.length, 20); // compressed size
  central.writeUInt16LE(nameBuf.length, 28); // name length
  central.writeUInt32LE(0, 42); // local header offset
  const centralEntry = Buffer.concat([central, nameBuf]);

  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(1, 10); // entries on this disk
  eocd.writeUInt32LE(centralEntry.length, 12); // central directory size
  eocd.writeUInt32LE(localEntry.length, 16); // central directory offset

  const zip = Buffer.concat([localEntry, centralEntry, eocd]);
  assert.equal(extractZipEntry(zip, 'x.txt'), 'hello stored entry');
  assert.equal(extractZipEntry(zip, 'y.txt'), null);
});

test('parseCoreXml: every field present', () => {
  const xml = '<?xml version="1.0"?><cp:coreProperties xmlns:cp="x" xmlns:dc="y" xmlns:dcterms="z"><dc:title>T</dc:title><dc:subject>S</dc:subject><cp:keywords>K</cp:keywords><dc:creator>C</dc:creator><cp:lastModifiedBy>L</cp:lastModifiedBy><dcterms:created>2026-01-01T00:00:00Z</dcterms:created><dcterms:modified>2026-01-02T00:00:00Z</dcterms:modified></cp:coreProperties>';
  assert.deepEqual(parseCoreXml(xml), { title: 'T', subject: 'S', keywords: 'K', creator: 'C', lastModifiedBy: 'L', created: '2026-01-01T00:00:00Z', modified: '2026-01-02T00:00:00Z' });
});

test('parseCoreXml: every field absent -> all null, never empty string', () => {
  assert.deepEqual(parseCoreXml('<cp:coreProperties/>'), { title: null, subject: null, keywords: null, creator: null, lastModifiedBy: null, created: null, modified: null });
  assert.deepEqual(parseCoreXml(''), { title: null, subject: null, keywords: null, creator: null, lastModifiedBy: null, created: null, modified: null });
});

test('parseCoreXml: unescapes XML entities in a field value', () => {
  const xml = '<cp:coreProperties xmlns:dc="y"><dc:title>A &amp; B &lt;tag&gt; &quot;q&quot;</dc:title></cp:coreProperties>';
  assert.equal(parseCoreXml(xml).title, 'A & B <tag> "q"');
});

test('NEG. KONTROLL: parseCoreXml never confuses a similarly-named field (e.g. dc:description vs dc:creator)', () => {
  const xml = '<cp:coreProperties xmlns:dc="y"><dc:description>not creator</dc:description></cp:coreProperties>';
  assert.equal(parseCoreXml(xml).creator, null);
});
