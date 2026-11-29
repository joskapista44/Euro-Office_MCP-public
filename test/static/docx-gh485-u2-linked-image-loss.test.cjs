'use strict';

/**
 * GH #485 U2: countExternalImageRelationships /
 * applyLinkedImageWarning / runLinkedImageLossCheck / applyLinkedImageLossCheck (src/server/
 * docx-write-tools.cjs) -- a best-effort PRE-write census of externally-linked (TargetMode=
 * External) image relationships, and a DEFINITIVE post-save check that none of them silently
 * became a dangling (media-part-missing) embed. The DS is KNOWN (GH #485 U1 LIVE) to resolve such
 * a link on open and re-embed it on save; when the target was unreachable the re-embed never
 * happens and the write tool used to report PASS regardless -- this unit closes that gap.
 *
 * The SAME "pre-write census is best-effort, post-save confirmation is a gate" split
 * docx-gh483-u4-noproof-dropped-warning.test.cjs already exercises for noProof marks, mirrored here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const {
  countExternalImageRelationships, applyLinkedImageWarning,
  runLinkedImageLossCheck, applyLinkedImageLossCheck,
} = require('../../src/server/docx-write-tools.cjs');

// the SAME hand-rolled multi-entry STORED zip pattern docx-core-xml.test.cjs's own "STORED entry"
// test and docx-gh483-u4-noproof-dropped-warning.test.cjs's minimalStoredZip already use.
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
const relsXmlOf = (...tags) => `<Relationships>${tags.join('')}</Relationships>`;
const externalRel = (id, target) => `<Relationship Id="${id}" Type="${IMG_TYPE}" Target="${target}" TargetMode="External"/>`;
const internalRel = (id, target) => `<Relationship Id="${id}" Type="${IMG_TYPE}" Target="${target}"/>`;
const relsZip = (relsXml, mediaEntries = []) => buildStoredZip([['word/_rels/document.xml.rels', Buffer.from(relsXml, 'utf8')], ...mediaEntries]);
// GH #485 U2d: a minimal WordprocessingML body with one <a:blip r:embed="..."/> per given rId, in
// order -- the SAME attribute shape docx-gh374-linked-image-probe.live.cjs's own `blipInParagraph`
// already produces/reads. One blip per paragraph (no two blips need to share a paragraph for this
// unit's own purposes).
const blipDoc = (...rIds) => `<w:document><w:body>${rIds.map(id => `<w:p><w:r><w:drawing><a:blip r:embed="${id}"/></w:drawing></w:r></w:p>`).join('')}</w:body></w:document>`;
const docAndRelsZip = (relsXml, documentXml, mediaEntries = []) => buildStoredZip([
  ['word/_rels/document.xml.rels', Buffer.from(relsXml, 'utf8')],
  ['word/document.xml', Buffer.from(documentXml, 'utf8')],
  ...mediaEntries,
]);

// ---- countExternalImageRelationships ----------------------------------------------------------

test('countExternalImageRelationships: no corePropertiesSource -> null, never throws', async () => {
  assert.equal(await countExternalImageRelationships(null, 'f1'), null);
  assert.equal(await countExternalImageRelationships(undefined, 'f1'), null);
});

test('countExternalImageRelationships: readPackage returns ok:false -> null', async () => {
  const src = { readPackage: async () => ({ ok: false, detail: 'denied' }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), null);
});

test('countExternalImageRelationships: readPackage throws -> null, caught, never propagates', async () => {
  const src = { readPackage: async () => { throw new Error('broker down'); } };
  assert.equal(await countExternalImageRelationships(src, 'f1'), null);
});

test('countExternalImageRelationships: word/_rels/document.xml.rels missing from the package -> 0, not null (a legitimate no-relationships document)', async () => {
  const src = { readPackage: async () => ({ ok: true, bytes: buildStoredZip([['word/document.xml', Buffer.from('<w:document/>')]]) }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), 0);
});

test('countExternalImageRelationships: counts ONLY external image relationships, never internal ones or non-image types', async () => {
  const rels = relsXmlOf(
    externalRel('rId1', 'https://a.example/1.png'),
    internalRel('rId2', 'media/image1.png'),
    externalRel('rId3', 'https://a.example/2.png'),
    `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://a.example/" TargetMode="External"/>`,
  );
  const src = { readPackage: async () => ({ ok: true, bytes: relsZip(rels) }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), 2);
});

test('countExternalImageRelationships: a document with no external image relationship -> 0, not null', async () => {
  const src = { readPackage: async () => ({ ok: true, bytes: relsZip(relsXmlOf(internalRel('rId2', 'media/image1.png'))) }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), 0);
});

// ---- U2e: the census must cover every header/footer part too,
// not just word/document.xml -- otherwise a linked image living ONLY in a header/footer gives
// census:0, the loss-check never even runs, and a real loss stays silent. ----------------------

test("countExternalImageRelationships (U2e, reviewer's example): an external image relationship ONLY in a header -- census 1, not 0", async () => {
  const headerRels = relsXmlOf(externalRel('rId1', 'https://a.example/header.png'));
  const bytes = buildStoredZip([
    ['word/_rels/document.xml.rels', Buffer.from(relsXmlOf(), 'utf8')],
    ['word/header1.xml', Buffer.from('<w:hdr/>', 'utf8')],
    ['word/_rels/header1.xml.rels', Buffer.from(headerRels, 'utf8')],
  ]);
  const src = { readPackage: async () => ({ ok: true, bytes }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), 1);
});

test('countExternalImageRelationships (U2e): a footer\'s own external relationship is counted too, summed WITH the document\'s own', async () => {
  const docRels = relsXmlOf(externalRel('rId1', 'https://a.example/doc.png'));
  const footerRels = relsXmlOf(externalRel('rId1', 'https://a.example/footer.png')); // same id, separate namespace
  const bytes = buildStoredZip([
    ['word/_rels/document.xml.rels', Buffer.from(docRels, 'utf8')],
    ['word/footer1.xml', Buffer.from('<w:ftr/>', 'utf8')],
    ['word/_rels/footer1.xml.rels', Buffer.from(footerRels, 'utf8')],
  ]);
  const src = { readPackage: async () => ({ ok: true, bytes }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), 2);
});

test('countExternalImageRelationships (U2e): a header part present but with NO rels of its own is skipped cleanly, never thrown', async () => {
  const bytes = buildStoredZip([
    ['word/_rels/document.xml.rels', Buffer.from(relsXmlOf(externalRel('rId1', 'https://a.example/doc.png')), 'utf8')],
    ['word/header1.xml', Buffer.from('<w:hdr/>', 'utf8')], // no word/_rels/header1.xml.rels at all
  ]);
  const src = { readPackage: async () => ({ ok: true, bytes }) };
  assert.equal(await countExternalImageRelationships(src, 'f1'), 1);
});

// ---- applyLinkedImageWarning -------------------------------------------------------------------

test('applyLinkedImageWarning: receipt.ok !== true -> passed through unchanged, no warning added even if count > 0', () => {
  const receipt = { ok: false, code: 'SOME_ERROR' };
  assert.deepEqual(applyLinkedImageWarning(receipt, 5), receipt);
});

test('applyLinkedImageWarning: count null/0/negative -> passed through unchanged', () => {
  const receipt = { ok: true };
  assert.deepEqual(applyLinkedImageWarning(receipt, null), receipt);
  assert.deepEqual(applyLinkedImageWarning(receipt, 0), receipt);
  assert.deepEqual(applyLinkedImageWarning(receipt, -1), receipt);
});

test('applyLinkedImageWarning: a positive count on a successful receipt adds the named warning, never touches ok/code', () => {
  const receipt = { ok: true, code: 'APPLIED' };
  const r = applyLinkedImageWarning(receipt, 2);
  assert.equal(r.ok, true);
  assert.equal(r.code, 'APPLIED');
  assert.deepEqual(r.warnings, ['linked-images-present-before-write:2']);
});

test('applyLinkedImageWarning: additive to a receipt that already carries other warnings, never replaces them', () => {
  const receipt = { ok: true, warnings: ['noproof-marks-dropped-on-save:1'] };
  const r = applyLinkedImageWarning(receipt, 2);
  assert.deepEqual(r.warnings, ['noproof-marks-dropped-on-save:1', 'linked-images-present-before-write:2']);
});

// ---- runLinkedImageLossCheck ------------------------------------------------------------------

const SAVED = { persistence: { state: 'FORCESAVE_CONFIRMED' } };

test('runLinkedImageLossCheck: preExternalImageCount null/0 -> null, never fetches the package', async () => {
  const src = { readPackage: async () => { throw new Error('must not be called'); } };
  assert.equal(await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: null }), null);
  assert.equal(await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 0 }), null);
});

test('runLinkedImageLossCheck: nothing was saved (persistence.state not FORCESAVE_CONFIRMED) -> null, never fetches the package', async () => {
  const src = { readPackage: async () => { throw new Error('must not be called'); } };
  const r = { persistence: { state: 'NOT_DISPATCHED' } };
  assert.equal(await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r, preExternalImageCount: 1 }), null);
});

test('runLinkedImageLossCheck: no corePropertiesSource -> NOT_MEASURED, named, lostCount null', async () => {
  const out = await runLinkedImageLossCheck({ corePropertiesSource: null, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.equal(out.status, 'NOT_MEASURED');
  assert.equal(out.lostCount, null);
  assert.equal(out.failureReason, 'no-broker-package-source');
});

test('runLinkedImageLossCheck: the saved-package read fails -> NOT_MEASURED, named with the broker detail', async () => {
  const src = { readPackage: async () => ({ ok: false, detail: 'ACCESS_DENIED' }) };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.equal(out.status, 'NOT_MEASURED');
  assert.equal(out.failureReason, 'ACCESS_DENIED');
});

test('runLinkedImageLossCheck: the saved-package read throws -> NOT_MEASURED, named, never propagates', async () => {
  const src = { readPackage: async () => { throw new Error('ECONNRESET'); } };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.equal(out.status, 'NOT_MEASURED');
  assert.match(out.failureReason, /ECONNRESET/);
});

test('runLinkedImageLossCheck: the WHOLE rels part vanished from the saved package -> LOST, lostCount = preExternalImageCount', async () => {
  const src = { readPackage: async () => ({ ok: true, bytes: buildStoredZip([['word/document.xml', Buffer.from('<w:document/>')]]) }) };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 2 });
  assert.deepEqual(out, { status: 'LOST', lostCount: 2, overheadMs: out.overheadMs, failureReason: null });
});

test('runLinkedImageLossCheck: an unreachable-target fixture (GH #485 U1e LIVE shape) -- the embed is now internal, but the media part is MISSING -> LOST', async () => {
  // what the DS actually does on an unreachable link (U1 LIVE, comment): the relationship
  // becomes internal (no more TargetMode=External), but no media part is ever written for it.
  const rels = relsXmlOf(internalRel('rId9', 'media/image9.png'));
  const doc = blipDoc('rId9');
  const src = { readPackage: async () => ({ ok: true, bytes: docAndRelsZip(rels, doc) }) }; // no word/media/image9.png entry at all
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.equal(out.status, 'LOST');
  assert.equal(out.lostCount, 1);
});

test('runLinkedImageLossCheck: a reachable-target fixture (GH #485 U1 LIVE shape) -- the embed is internal AND the media part exists -> PRESERVED', async () => {
  // what the DS does on a reachable link (U1 LIVE, comment): the image is downloaded and
  // genuinely embedded -- a real media part exists at the resolved path.
  const rels = relsXmlOf(internalRel('rId9', 'media/image9.png'));
  const doc = blipDoc('rId9');
  const src = { readPackage: async () => ({ ok: true, bytes: docAndRelsZip(rels, doc, [['word/media/image9.png', Buffer.from('fake-png-bytes')]]) }) };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.deepEqual(out, { status: 'PRESERVED', lostCount: 0, overheadMs: out.overheadMs, failureReason: null });
});

// ---- U2d: lostCount counts BLIPS (images), never
// distinct relationships -- the DS collapses several external relationships sharing one target
// onto ONE internal rId on save; a relationship-count undercounts the user-visible image loss. ----

test("runLinkedImageLossCheck (U2d LIVE finding): THREE blips collapsed onto the SAME now-missing rId -- lostCount 3, not 1 (the exact LIVE shape: three links to the same URL, the DS collapses them to one relationship)", async () => {
  const rels = relsXmlOf(internalRel('rId9', 'media/image2.png'));
  const doc = blipDoc('rId9', 'rId9', 'rId9');
  const src = { readPackage: async () => ({ ok: true, bytes: docAndRelsZip(rels, doc) }) }; // media/image2.png missing
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 3 });
  assert.equal(out.status, 'LOST');
  assert.equal(out.lostCount, 3);
});

test("runLinkedImageLossCheck (U2d, reviewer's example): two DISTINCT relationships, only one missing -- only the blips pointing AT the missing one are counted", async () => {
  const rels = relsXmlOf(internalRel('rId1', 'media/image1.png'), internalRel('rId2', 'media/image2.png'));
  // two blips on the surviving rId1, three on the missing rId2
  const doc = blipDoc('rId1', 'rId1', 'rId2', 'rId2', 'rId2');
  const src = { readPackage: async () => ({ ok: true, bytes: docAndRelsZip(rels, doc, [['word/media/image1.png', Buffer.from('ok')]]) }) };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 2 });
  assert.equal(out.status, 'LOST');
  assert.equal(out.lostCount, 3);
});

test('runLinkedImageLossCheck (U2d): a missing media part referenced from a HEADER blip is counted too -- the header has its OWN rels (a separate id-namespace), never resolved against the document\'s own rels', async () => {
  const docRels = relsXmlOf(internalRel('rId1', 'media/image1.png'));
  const docXml = blipDoc('rId1'); // this one survives
  const headerRels = relsXmlOf(internalRel('rId1', 'media/headerimg.png')); // the SAME id 'rId1', a DIFFERENT namespace, missing media
  const headerXml = blipDoc('rId1');
  const bytes = buildStoredZip([
    ['word/_rels/document.xml.rels', Buffer.from(docRels, 'utf8')],
    ['word/document.xml', Buffer.from(docXml, 'utf8')],
    ['word/media/image1.png', Buffer.from('ok')],
    ['word/_rels/header1.xml.rels', Buffer.from(headerRels, 'utf8')],
    ['word/header1.xml', Buffer.from(headerXml, 'utf8')],
  ]);
  const src = { readPackage: async () => ({ ok: true, bytes }) };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.equal(out.status, 'LOST');
  assert.equal(out.lostCount, 1, 'only the header blip is lost -- the document.xml rId1 is a SEPARATE, surviving relationship');
});

test('runLinkedImageLossCheck (U2d): a footer part is scanned too, and a header/footer part with NO rels of its own is skipped cleanly (no crash, no false loss)', async () => {
  const docRels = relsXmlOf(internalRel('rId9', 'media/image9.png'));
  const docXml = blipDoc('rId9');
  const footerRels = relsXmlOf(internalRel('rId1', 'media/footerimg.png'));
  const footerXml = blipDoc('rId1');
  const bytes = buildStoredZip([
    ['word/_rels/document.xml.rels', Buffer.from(docRels, 'utf8')],
    ['word/document.xml', Buffer.from(docXml, 'utf8')],
    ['word/media/image9.png', Buffer.from('ok')],
    ['word/header1.xml', Buffer.from('<w:hdr/>', 'utf8')], // present, but NO word/_rels/header1.xml.rels
    ['word/footer1.xml', Buffer.from(footerXml, 'utf8')],
    ['word/_rels/footer1.xml.rels', Buffer.from(footerRels, 'utf8')], // media/footerimg.png missing
  ]);
  const src = { readPackage: async () => ({ ok: true, bytes }) };
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
  assert.equal(out.status, 'LOST');
  assert.equal(out.lostCount, 1, 'the document part is fine; only the footer blip is lost');
});

test('runLinkedImageLossCheck: a relationship that is STILL external in the saved package (the link survived) is never counted as a loss', () =>
  (async () => {
    const rels = relsXmlOf(externalRel('rId9', 'https://a.example/1.png'));
    const src = { readPackage: async () => ({ ok: true, bytes: relsZip(rels) }) };
    const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 1 });
    assert.equal(out.status, 'PRESERVED');
  })());

test('runLinkedImageLossCheck: multiple pre-existing links, only SOME lost -> LOST with the exact count, not preExternalImageCount', async () => {
  const rels = relsXmlOf(internalRel('rId1', 'media/image1.png'), internalRel('rId2', 'media/image2.png'));
  const doc = blipDoc('rId1', 'rId2');
  const src = { readPackage: async () => ({ ok: true, bytes: docAndRelsZip(rels, doc, [['word/media/image1.png', Buffer.from('ok')]]) }) }; // image2.png missing
  const out = await runLinkedImageLossCheck({ corePropertiesSource: src, v: { fileId: 'f1' }, r: SAVED, preExternalImageCount: 2 });
  assert.equal(out.status, 'LOST');
  assert.equal(out.lostCount, 1);
});

// ---- applyLinkedImageLossCheck -----------------------------------------------------------------

test('applyLinkedImageLossCheck: llc null -> passed through unchanged', () => {
  const receipt = { ok: true };
  assert.deepEqual(applyLinkedImageLossCheck(receipt, null), receipt);
});

test('applyLinkedImageLossCheck: PRESERVED -> additive only, persistence.linkedImageLoss carried, ok/code untouched', () => {
  const receipt = { ok: true, code: 'APPLIED', persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const llc = { status: 'PRESERVED', lostCount: 0, overheadMs: 3, failureReason: null };
  const r = applyLinkedImageLossCheck(receipt, llc);
  assert.equal(r.ok, true);
  assert.equal(r.code, 'APPLIED');
  assert.deepEqual(r.persistence.linkedImageLoss, llc);
});

test('applyLinkedImageLossCheck: LOST flips ok:false, code LINKED_IMAGE_LOST, names the count in the reason', () => {
  const receipt = { ok: true, code: 'APPLIED', persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const llc = { status: 'LOST', lostCount: 2, overheadMs: 3, failureReason: null };
  const r = applyLinkedImageLossCheck(receipt, llc);
  assert.equal(r.ok, false);
  assert.equal(r.code, 'LINKED_IMAGE_LOST');
  assert.match(r.reason, /2 externally-linked image/);
  assert.deepEqual(r.persistence.linkedImageLoss, llc);
});

test('applyLinkedImageLossCheck: NOT_MEASURED flips ok:false, code LINKED_IMAGE_LOSS_NOT_MEASURED -- a known-possible loss is never silently PASS', () => {
  const receipt = { ok: true, code: 'APPLIED', persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const llc = { status: 'NOT_MEASURED', lostCount: null, overheadMs: 3, failureReason: 'ACCESS_DENIED' };
  const r = applyLinkedImageLossCheck(receipt, llc);
  assert.equal(r.ok, false);
  assert.equal(r.code, 'LINKED_IMAGE_LOSS_NOT_MEASURED');
  assert.match(r.reason, /ACCESS_DENIED/);
});

// ---- the NEG the live round will carry: a document with no linked image at all --------------

test('NEG. KONTROLL: a document with no external image relationship -- the full pre+post pipeline adds nothing, receipt byte-identical to a plain success', async () => {
  const receipt = { ok: true, code: 'APPLIED', persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const preExternalImageCount = 0; // the census measured none
  const warned = applyLinkedImageWarning(receipt, preExternalImageCount);
  assert.deepEqual(warned, receipt, 'no warning, no new field');
  const llc = await runLinkedImageLossCheck({ corePropertiesSource: { readPackage: async () => { throw new Error('must not be called'); } }, v: { fileId: 'f1' }, r: warned, preExternalImageCount });
  assert.equal(llc, null, 'the loss check never even runs when there was nothing to lose');
  assert.deepEqual(applyLinkedImageLossCheck(warned, llc), receipt);
});
