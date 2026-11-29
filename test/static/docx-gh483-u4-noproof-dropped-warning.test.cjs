'use strict';

/**
 * GH #483 U4 (part 3): countStoredNoProofMarks + applyNoProofDroppedWarning (src/server/
 * docx-write-tools.cjs) -- a best-effort, additive-only warning that a successful write's own save
 * MAY have silently dropped pre-existing `w:noProof` marks elsewhere in the document (U2c LIVE
 * #ref + the x2t-only round-trip #ref: the document server's converter drops ALL of them on
 * EVERY save, independent of what the write touched). Never a gate: a failed pre-read must never
 * block or alter the write, and the warning itself must never flip `ok`/`code`.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { countStoredNoProofMarks, applyNoProofDroppedWarning } = require('../../src/server/docx-write-tools.cjs');

// the SAME hand-rolled single-entry STORED zip pattern test/static/docx-core-xml.test.cjs already
// uses for extractZipEntry's own offline tests -- never a second zip-reading implementation.
function minimalStoredZip(name, data) {
  const nameBuf = Buffer.from(name, 'utf8');
  const local = Buffer.alloc(30);
  local.writeUInt32LE(0x04034b50, 0);
  local.writeUInt16LE(0, 8);
  local.writeUInt32LE(data.length, 18);
  local.writeUInt32LE(data.length, 22);
  local.writeUInt16LE(nameBuf.length, 26);
  const localEntry = Buffer.concat([local, nameBuf, data]);
  const central = Buffer.alloc(46);
  central.writeUInt32LE(0x02014b50, 0);
  central.writeUInt16LE(0, 10);
  central.writeUInt32LE(data.length, 20);
  central.writeUInt16LE(nameBuf.length, 28);
  central.writeUInt32LE(0, 42);
  const centralEntry = Buffer.concat([central, nameBuf]);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(1, 10);
  eocd.writeUInt32LE(centralEntry.length, 12);
  eocd.writeUInt32LE(localEntry.length, 16);
  return Buffer.concat([localEntry, centralEntry, eocd]);
}

const docXml = (...paras) => `<w:document><w:body>${paras.join('')}</w:body></w:document>`;
const para = (...runs) => `<w:p>${runs.join('')}</w:p>`;
const run = (text, rPrInner = '') => `<w:r>${rPrInner ? `<w:rPr>${rPrInner}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>`;
const zipWithDocumentXml = xml => minimalStoredZip('word/document.xml', Buffer.from(xml, 'utf8'));

test('countStoredNoProofMarks: no corePropertiesSource -> null, never throws', async () => {
  assert.equal(await countStoredNoProofMarks(null, 'f1'), null);
  assert.equal(await countStoredNoProofMarks(undefined, 'f1'), null);
});

test('countStoredNoProofMarks: readPackage returns ok:false -> null', async () => {
  const src = { readPackage: async () => ({ ok: false, detail: 'denied' }) };
  assert.equal(await countStoredNoProofMarks(src, 'f1'), null);
});

test('countStoredNoProofMarks: readPackage throws -> null, caught, never propagates', async () => {
  const src = { readPackage: async () => { throw new Error('broker down'); } };
  assert.equal(await countStoredNoProofMarks(src, 'f1'), null);
});

test('countStoredNoProofMarks: word/document.xml missing from the package -> null', async () => {
  const src = { readPackage: async () => ({ ok: true, bytes: minimalStoredZip('docProps/core.xml', Buffer.from('<x/>')) }) };
  assert.equal(await countStoredNoProofMarks(src, 'f1'), null);
});

test('countStoredNoProofMarks: counts ONLY genuinely-ON (true) marks, never "unrecognized-val" or false', async () => {
  const xml = docXml(
    para(run('a', '<w:noProof/>'), run('b', '<w:noProof w:val="1"/>')),
    para(run('c', '<w:noProof w:val="0"/>'), run('d', '<w:noProof w:val="weird"/>'), run('e')),
  );
  const src = { readPackage: async fileId => ({ ok: true, bytes: zipWithDocumentXml(xml), detail: fileId }) };
  assert.equal(await countStoredNoProofMarks(src, 'f1'), 2, '"a" and "b" are the only strict true marks');
});

test('countStoredNoProofMarks: a document with no noProof marks at all -> 0, not null (the read itself succeeded)', async () => {
  const xml = docXml(para(run('plain text')));
  const src = { readPackage: async () => ({ ok: true, bytes: zipWithDocumentXml(xml) }) };
  assert.equal(await countStoredNoProofMarks(src, 'f1'), 0);
});

test('applyNoProofDroppedWarning: receipt.ok !== true -> passed through unchanged, no warning added even if count > 0', () => {
  const receipt = { ok: false, code: 'SOME_ERROR' };
  assert.deepEqual(applyNoProofDroppedWarning(receipt, 5), receipt);
});

test('applyNoProofDroppedWarning: count null/0/negative -> passed through unchanged', () => {
  const receipt = { ok: true };
  assert.deepEqual(applyNoProofDroppedWarning(receipt, null), receipt);
  assert.deepEqual(applyNoProofDroppedWarning(receipt, 0), receipt);
  assert.deepEqual(applyNoProofDroppedWarning(receipt, -1), receipt);
});

test('applyNoProofDroppedWarning: a positive count on a successful receipt adds the named warning, never touches ok/code', () => {
  const receipt = { ok: true, code: 'APPLIED' };
  const r = applyNoProofDroppedWarning(receipt, 3);
  assert.equal(r.ok, true);
  assert.equal(r.code, 'APPLIED');
  assert.deepEqual(r.warnings, ['noproof-marks-dropped-on-save:3']);
});

test('applyNoProofDroppedWarning: additive to a receipt that already carries other warnings, never replaces them', () => {
  const receipt = { ok: true, warnings: ['something-else'] };
  const r = applyNoProofDroppedWarning(receipt, 1);
  assert.deepEqual(r.warnings, ['something-else', 'noproof-marks-dropped-on-save:1']);
});
