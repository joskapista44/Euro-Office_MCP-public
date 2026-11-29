'use strict';

/**
 * GH #497 U2: restoreLinkedImages / externalLinkedBlipCount (src/adapters/docx/linked-image-restore.cjs) -- the PURE package step that puts externally linked images back
 * after the document server saved them embedded. RED/GREEN on synthetic packages shaped after the measured DS output (GH #497 U1..U1e LIVE): r:embed on new rIds, a media
 * part per image (or none for an unreachable target), several blips sharing ONE embedded relationship.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { restoreLinkedImages, externalLinkedBlipCount, readZipEntries, writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const URL_OK = 'https://example.invalid/ok.png'; const URL_BAD = 'https://example.invalid/bad.png';
const blip = a => `<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip ${a} xmlns:r="x"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const doc = (...a) => `<w:document><w:body><w:p><w:r><w:t>intro</w:t></w:r></w:p>${a.map(blip).join('')}<w:p><w:r><w:t>target</w:t></w:r></w:p></w:body></w:document>`;
const rels = (...tags) => `<Relationships xmlns="p">${tags.join('')}</Relationships>`;
const ext = (id, url) => `<Relationship Id="${id}" Type="${R}" Target="${url}" TargetMode="External"/>`;
const int = (id, t) => `<Relationship Id="${id}" Type="${R}" Target="${t}"/>`;
const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0, 255, 1, 2]);
const pkg = parts => writeZipEntries(new Map(Object.entries(parts).map(([k, v]) => [k, Buffer.isBuffer(v) ? v : Buffer.from(v, 'utf8')])));
const PRE = () => pkg({ 'word/document.xml': doc('r:link="rIdLinkOk"', 'r:link="rIdLinkBad"'), 'word/_rels/document.xml.rels': rels(ext('rIdLinkOk', URL_OK), ext('rIdLinkBad', URL_BAD)), 'word/styles.xml': '<w:styles/>' });
const POST_BOTH = () => pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png'), int('rId9', 'media/image2.png')), 'word/media/image1.png': PNG, 'word/media/image2.png': PNG, 'word/styles.xml': '<w:styles/>' });
const text = (bytes, name) => readZipEntries(bytes).get(name).toString('utf8');

test('GREEN: both embedded images go back onto their ORIGINAL external relationships (original Ids, original targets), the embedded rels and their media parts are gone, other parts are byte-identical', () => {
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: POST_BOTH() });
  assert.equal(r.ok, true); assert.equal(r.restored, 2);
  const d = text(r.bytes, 'word/document.xml'); const rl = text(r.bytes, 'word/_rels/document.xml.rels');
  assert.match(d, /r:link="rIdLinkOk"/); assert.match(d, /r:link="rIdLinkBad"/); assert.doesNotMatch(d, /r:embed/);
  assert.match(rl, new RegExp(`Id="rIdLinkOk"[^>]*Target="${URL_OK}"[^>]*TargetMode="External"`)); assert.match(rl, new RegExp(`Id="rIdLinkBad"[^>]*Target="${URL_BAD}"[^>]*TargetMode="External"`));
  assert.doesNotMatch(rl, /rId8|rId9|media\//);
  const out = readZipEntries(r.bytes);
  assert.deepEqual([...out.keys()].sort(), ['word/_rels/document.xml.rels', 'word/document.xml', 'word/styles.xml']);
  assert.equal(out.get('word/styles.xml').toString(), '<w:styles/>');
  assert.match(d, /intro/); assert.match(d, /target/); // the rest of the document survives
});
test('GREEN: an UNREACHABLE target left no media part at all (a dangling embedded relationship) -- it is restored too, nothing to delete', () => {
  const post = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png'), int('rId9', 'media/image2.png')), 'word/media/image1.png': PNG });
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: post });
  assert.equal(r.ok, true); assert.equal(r.restored, 2); assert.doesNotMatch(text(r.bytes, 'word/_rels/document.xml.rels'), /media\//);
});
test('GREEN: SEVERAL blips sharing ONE embedded relationship (the DS collapses same-target links, #485 U2d) -> every blip gets its link; the shared rel + media go once', () => {
  const pre = pkg({ 'word/document.xml': doc('r:link="rA"', 'r:link="rB"', 'r:link="rC"'), 'word/_rels/document.xml.rels': rels(ext('rA', URL_OK), ext('rB', URL_OK), ext('rC', URL_OK)) });
  const post = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId8"', 'r:embed="rId8"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png')), 'word/media/image1.png': PNG });
  const r = restoreLinkedImages({ preBytes: pre, postBytes: post });
  assert.equal(r.ok, true); assert.equal(r.restored, 3);
  assert.deepEqual((text(r.bytes, 'word/document.xml').match(/r:link="(\w+)"/g)), ['r:link="rA"', 'r:link="rB"', 'r:link="rC"']);
  assert.equal(readZipEntries(r.bytes).has('word/media/image1.png'), false);
});
test('GREEN: a link/embed MIX keeps the genuinely embedded image untouched (its relationship and media stay), only the linked one is restored', () => {
  const pre = pkg({ 'word/document.xml': doc('r:embed="rE"', 'r:link="rL"'), 'word/_rels/document.xml.rels': rels(int('rE', 'media/own.png'), ext('rL', URL_OK)), 'word/media/own.png': PNG });
  const post = pkg({ 'word/document.xml': doc('r:embed="rId5"', 'r:embed="rId6"'), 'word/_rels/document.xml.rels': rels(int('rId5', 'media/own.png'), int('rId6', 'media/new.png')), 'word/media/own.png': PNG, 'word/media/new.png': PNG });
  const r = restoreLinkedImages({ preBytes: pre, postBytes: post });
  assert.equal(r.ok, true); assert.equal(r.restored, 1);
  const out = readZipEntries(r.bytes); assert.equal(out.has('word/media/own.png'), true); assert.equal(out.has('word/media/new.png'), false);
  assert.match(out.get('word/document.xml').toString(), /r:embed="rId5"/); assert.match(out.get('word/document.xml').toString(), /r:link="rL"/);
  assert.deepEqual(out.get('word/media/own.png'), PNG);
});
test('GREEN: the original Id is TAKEN in the saved package -> a fresh Id; a media part another relationship still targets is kept', () => {
  const pre = pkg({ 'word/document.xml': doc('r:link="rId8"'), 'word/_rels/document.xml.rels': rels(ext('rId8', URL_OK)) });
  const post = pkg({ 'word/document.xml': doc('r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/other.png'), int('rId9', 'media/shared.png'), int('rId10', 'media/shared.png')), 'word/media/other.png': PNG, 'word/media/shared.png': PNG });
  const r = restoreLinkedImages({ preBytes: pre, postBytes: post });
  assert.equal(r.ok, true);
  assert.match(text(r.bytes, 'word/document.xml'), /r:link="rIdLnk1"/); assert.match(text(r.bytes, 'word/_rels/document.xml.rels'), /Id="rId8"[^>]*Target="media\/other.png"/);
  assert.equal(readZipEntries(r.bytes).has('word/media/shared.png'), true); // rId10 still targets it
});
test('GREEN: a HEADER part with its own relationships is restored against ITS OWN rels', () => {
  const pre = pkg({ 'word/document.xml': doc(), 'word/_rels/document.xml.rels': rels(), 'word/header1.xml': doc('r:link="rH"'), 'word/_rels/header1.xml.rels': rels(ext('rH', URL_OK)) });
  const post = pkg({ 'word/document.xml': doc(), 'word/_rels/document.xml.rels': rels(), 'word/header1.xml': doc('r:embed="rId3"'), 'word/_rels/header1.xml.rels': rels(int('rId3', 'media/h.png')), 'word/media/h.png': PNG });
  const r = restoreLinkedImages({ preBytes: pre, postBytes: post });
  assert.equal(r.ok, true); assert.match(text(r.bytes, 'word/header1.xml'), /r:link="rH"/); assert.match(text(r.bytes, 'word/_rels/header1.xml.rels'), /Id="rH"[^>]*TargetMode="External"/);
});
test('GREEN: idempotent -- a restored package needs nothing more (NOTHING_TO_RESTORE, ok:false, no bytes)', () => {
  const once = restoreLinkedImages({ preBytes: PRE(), postBytes: POST_BOTH() });
  const again = restoreLinkedImages({ preBytes: PRE(), postBytes: once.bytes });
  assert.equal(again.ok, false); assert.equal(again.code, 'NOTHING_TO_RESTORE'); assert.equal(again.bytes, undefined);
});
test('NEG: a document with NO linked image -> NOTHING_TO_RESTORE (no extra step, nothing rewritten)', () => {
  const plain = pkg({ 'word/document.xml': doc('r:embed="rE"'), 'word/_rels/document.xml.rels': rels(int('rE', 'media/a.png')), 'word/media/a.png': PNG });
  const r = restoreLinkedImages({ preBytes: plain, postBytes: plain });
  assert.equal(r.ok, false); assert.equal(r.code, 'NOTHING_TO_RESTORE'); assert.equal(externalLinkedBlipCount(plain), 0);
});
test('RED: the write changed the NUMBER of images -> BLIP_SEQUENCE_CHANGED, named, nothing rewritten (never a guess)', () => {
  const post = pkg({ 'word/document.xml': doc('r:embed="rId8"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png')), 'word/media/image1.png': PNG });
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: post });
  assert.equal(r.ok, false); assert.equal(r.code, 'BLIP_SEQUENCE_CHANGED'); assert.match(r.reason, /2 before, 1 after/); assert.equal(r.restored, 0);
});
test('RED: a link that now points to ANOTHER target -> LINK_TARGET_CHANGED; unreadable pre / post -> named refusals; a missing saved rels part -> RELS_UNREADABLE', () => {
  const moved = pkg({ 'word/document.xml': doc('r:link="rX"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(ext('rX', 'https://elsewhere.invalid/x.png'), int('rId9', 'media/i.png')), 'word/media/i.png': PNG });
  assert.equal(restoreLinkedImages({ preBytes: PRE(), postBytes: moved }).code, 'LINK_TARGET_CHANGED');
  assert.equal(restoreLinkedImages({ preBytes: Buffer.from('not a zip'), postBytes: POST_BOTH() }).code, 'PRE_UNREADABLE');
  assert.equal(restoreLinkedImages({ preBytes: PRE(), postBytes: Buffer.from('not a zip') }).code, 'POST_UNREADABLE');
  assert.equal(restoreLinkedImages({ preBytes: PRE(), postBytes: pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"') }) }).code, 'RELS_UNREADABLE');
});
test('externalLinkedBlipCount counts linked BLIPS (not relationships): 2 for the pre package, 0 for the saved one, null for a non-zip', () => {
  assert.equal(externalLinkedBlipCount(PRE()), 2); assert.equal(externalLinkedBlipCount(POST_BOTH()), 0); assert.equal(externalLinkedBlipCount(Buffer.from('x')), null);
});
test('the rewritten package is a valid zip: every entry reads back, the media bytes that stay are byte-identical (the writer is binary-safe)', () => {
  const pre = pkg({ 'word/document.xml': doc('r:link="rL"', 'r:embed="rE"'), 'word/_rels/document.xml.rels': rels(ext('rL', URL_OK), int('rE', 'media/keep.png')), 'word/media/keep.png': PNG });
  const post = pkg({ 'word/document.xml': doc('r:embed="rId5"', 'r:embed="rId6"'), 'word/_rels/document.xml.rels': rels(int('rId5', 'media/new.png'), int('rId6', 'media/keep.png')), 'word/media/new.png': PNG, 'word/media/keep.png': PNG });
  const r = restoreLinkedImages({ preBytes: pre, postBytes: post });
  assert.equal(r.ok, true); assert.deepEqual(readZipEntries(r.bytes).get('word/media/keep.png'), PNG);
});

// ---- U2c (a maintainer's LIVE review #ref): the replaced embedded relationships, their media parts and the Content_Types overrides leave with the restore; the integrity check proves it
const { imageIntegrity } = require('../../src/adapters/docx/linked-image-restore.cjs');
test('U2c RED/GREEN (the REAL DS save shape): rId8 -> media/image1.png EXISTS, rId9 -> media/image2.png is MISSING (unreachable target) -> after the restore: 0 orphan media, 0 broken internal relationship, no embedded relationship left', () => {
  const post = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png'), int('rId9', 'media/image2.png')), 'word/media/image1.png': PNG });
  const before = imageIntegrity(post);
  assert.deepEqual(before.orphanMedia, []); assert.equal(before.brokenInternalImageRels.length, 1); // the DS leftover shape: a broken relationship (image2.png is not in the package)
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: post });
  assert.equal(r.ok, true);
  const after = imageIntegrity(r.bytes);
  assert.deepEqual(after, { orphanMedia: [], brokenInternalImageRels: [] });
  assert.doesNotMatch(text(r.bytes, 'word/_rels/document.xml.rels'), /rId8|rId9|media\//);
});
test('U2c: the integrity check SEES leftovers (RED control): an orphan media part, and an internal image relationship with no media part; a clean package is clean; a non-zip is null', () => {
  const orphan = pkg({ 'word/document.xml': doc(), 'word/_rels/document.xml.rels': rels(), 'word/media/stray.png': PNG });
  assert.deepEqual(imageIntegrity(orphan).orphanMedia, ['word/media/stray.png']);
  assert.equal(imageIntegrity(pkg({ 'word/document.xml': doc('r:embed="r1"'), 'word/_rels/document.xml.rels': rels(int('r1', 'media/gone.png')) })).brokenInternalImageRels[0].id, 'r1');
  assert.deepEqual(imageIntegrity(PRE()), { orphanMedia: [], brokenInternalImageRels: [] }); assert.equal(imageIntegrity(Buffer.from('x')), null);
});
test('U2c: the media part\'s own [Content_Types].xml Override goes with it; a Default by extension stays', () => {
  const ct = '<Types xmlns="c"><Default Extension="png" ContentType="image/png"/><Override PartName="/word/media/image1.png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="m"/></Types>';
  const post = pkg({ '[Content_Types].xml': ct, 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png'), int('rId9', 'media/image1.png')), 'word/media/image1.png': PNG });
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: post });
  const out = text(r.bytes, '[Content_Types].xml');
  assert.doesNotMatch(out, /media\/image1\.png/); assert.match(out, /Extension="png"/); assert.match(out, /word\/document\.xml/);
});
test('U2c: a plain non-r: attribute that merely CONTAINS the id string (a bookmark name) does not keep the embedded relationship', () => {
  const plain = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"').replace('intro', '<w:bookmarkStart w:id="0" w:name="rId8"/>intro'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png'), int('rId9', 'media/2.png')), 'word/media/1.png': PNG, 'word/media/2.png': PNG });
  const b = restoreLinkedImages({ preBytes: PRE(), postBytes: plain });
  assert.equal(b.ok, true); assert.doesNotMatch(text(b.bytes, 'word/_rels/document.xml.rels'), /rId8/); assert.deepEqual(imageIntegrity(b.bytes), { orphanMedia: [], brokenInternalImageRels: [] });
});

// ---- U2d (a maintainer's LIVE review #ref): the document server writes a SECOND reference to the embedded picture -- a compatibility fallback (mc:AlternateContent / mc:Fallback, VML v:imagedata r:id)
const ac = (embedId, vmlId) => `<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="${embedId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:imagedata r:id="${vmlId}" o:title=""/></v:shape></w:pict></mc:Fallback></mc:AlternateContent>`;
const docAc = (...ids) => `<w:document><w:body><w:p><w:r><w:t>intro</w:t></w:r></w:p>${ids.map(i => `<w:p><w:r>${ac(i, i)}</w:r></w:p>`).join('')}<w:p><w:r><w:t>target</w:t></w:r></w:p></w:body></w:document>`;
test('U2d RED/GREEN (the REAL DS save shape from the LIVE retainedRels): DrawingML r:embed + a VML fallback r:id on the SAME rId8/rId9 -> the fallback goes, the Choice stays as a link, the embedded rels + media go, the integrity (blip-based) is clean', () => {
  const post = pkg({ 'word/document.xml': docAc('rId8', 'rId9'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png'), int('rId9', 'media/image2.png')), 'word/media/image1.png': PNG });
  assert.equal(imageIntegrity(post).brokenInternalImageRels.length, 1);
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: post });
  assert.equal(r.ok, true); assert.equal(r.restored, 2);
  const d = text(r.bytes, 'word/document.xml');
  assert.doesNotMatch(d, /mc:Fallback|v:imagedata|rId8|rId9/); assert.match(d, /<mc:AlternateContent><mc:Choice Requires="wps">/); assert.match(d, /r:link="rIdLinkOk"/); assert.match(d, /r:link="rIdLinkBad"/);
  assert.doesNotMatch(text(r.bytes, 'word/_rels/document.xml.rels'), /rId8|rId9|media\//);
  assert.deepEqual(imageIntegrity(r.bytes), { orphanMedia: [], brokenInternalImageRels: [] });
  assert.equal(r.actions.filter(a => a.removedFallbackFor).length, 2);
  assert.deepEqual(r.actions.find(a => a.removedFallbackFor === 'rId8').referencedBy, ['r:id']);
});
test('U2d RED (the old behaviour is what the LIVE FAIL showed): the blip-based integrity calls a media part that only a fallback references ORPHAN -- exactly like the independent stored reader; a retained rel does not clear it', () => {
  const stuck = pkg({ 'word/document.xml': docAc('rId8').replace(/<a:blip r:embed="rId8"\/>/, '<a:blip r:link="rIdX"/>'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/image1.png'), ext('rIdX', URL_OK)), 'word/media/image1.png': PNG });
  assert.deepEqual(imageIntegrity(stuck).orphanMedia, ['word/media/image1.png']);
});
test('U2d: a reference OUTSIDE an alternate-content fallback (a bare VML w:pict) is NOT rewritten -> EMBED_REFERENCED_OUTSIDE_FALLBACK, named with the attribute, nothing changed (all-or-nothing)', () => {
  const bare = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"').replace('</w:body>', '<w:p><w:pict><v:imagedata r:id="rId8"/></w:pict></w:p></w:body>'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png'), int('rId9', 'media/2.png')), 'word/media/1.png': PNG, 'word/media/2.png': PNG });
  const r = restoreLinkedImages({ preBytes: PRE(), postBytes: bare });
  assert.equal(r.ok, false); assert.equal(r.code, 'EMBED_REFERENCED_OUTSIDE_FALLBACK'); assert.match(r.reason, /rId8 is also referenced by r:id outside an alternate-content fallback/); assert.equal(r.bytes, undefined);
});
test('U2d: the Fallback is removed ONLY where it references a replaced image -- a Fallback of an unrelated picture stays', () => {
  const pre = pkg({ 'word/document.xml': doc('r:link="rA"', 'r:embed="rE"'), 'word/_rels/document.xml.rels': rels(ext('rA', URL_OK), int('rE', 'media/own.png')), 'word/media/own.png': PNG });
  const post = pkg({ 'word/document.xml': `<w:document><w:body><w:p><w:r>${ac('rId8', 'rId8')}</w:r></w:p><w:p><w:r>${ac('rId5', 'rId5')}</w:r></w:p></w:body></w:document>`, 'word/_rels/document.xml.rels': rels(int('rId8', 'media/new.png'), int('rId5', 'media/own.png')), 'word/media/new.png': PNG, 'word/media/own.png': PNG });
  const r = restoreLinkedImages({ preBytes: pre, postBytes: post });
  assert.equal(r.ok, true);
  const d = text(r.bytes, 'word/document.xml');
  assert.equal((d.match(/<mc:Fallback/g) || []).length, 1); assert.match(d, /r:id="rId5"/); assert.doesNotMatch(d, /r:id="rId8"/);
  assert.equal(readZipEntries(r.bytes).has('word/media/own.png'), true); assert.equal(readZipEntries(r.bytes).has('word/media/new.png'), false);
});
