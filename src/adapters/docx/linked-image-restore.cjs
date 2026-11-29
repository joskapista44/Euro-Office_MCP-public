'use strict';

/**
 * GH #497 U2: the PURE package step that puts externally-linked images (r:link + TargetMode="External") back after a docx write.
 *
 * WHY (GH #485 U1..U1e, LIVE prod): the document server resolves a linked image on open and saves it EMBEDDED after any other successful write -- a reachable
 * target becomes an embedded media part (the link is lost), an unreachable one leaves no media part (the image is lost). There is no in-session public way to keep
 * the link, but the STORED package can be rewritten after the save: each such image goes back onto an external image relationship to its ORIGINAL target.
 *
 * WHAT: `restoreLinkedImages({ preBytes, postBytes })` takes the package as it was stored BEFORE the write and as the save left it, and returns the rewritten post-save
 * package. Images are matched by their ORDER in each part (document.xml + every headerN/footerN): the part's blips are listed in document order before and after; a part whose
 * blip COUNT changed (an image was added/removed by the write) is REFUSED, never guessed -- the user is told, nothing is rewritten (all-or-nothing). A blip that was a link
 * before and is an embed after is rewritten to `r:link` on an external relationship with the ORIGINAL target (the original Id when it is free, else a fresh one); the
 * embedded relationship nothing references any more and its media part (when no other relationship targets it) are removed. Every other part is carried over byte for byte.
 *
 * Pure: no I/O. Never throws -- a package it cannot read is a named refusal.
 */

const zlib = require('node:zlib');
const { imageRelationships, resolveMediaPartName, partRelsPath } = require('./linked-image-relations.cjs');

const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const BLIP = /<a:blip\b[^>]*>/g;
const BLIP_REF = /\b(r:embed|r:link)="([^"]*)"/;

const { crc32 } = require('../../shared/crc32.cjs');

/** every entry of a zip as { name -> Buffer } (inflated), in central-directory order; null for anything that is not a readable zip */
function readZipEntries(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) return null;
  let eocd = -1;
  for (let i = buf.length - 22; i >= 0; i -= 1) { if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) return null;
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  const out = new Map();
  try {
    for (let k = 0; k < count; k += 1) {
      if (off + 46 > buf.length || buf.readUInt32LE(off) !== 0x02014b50) return null;
      const method = buf.readUInt16LE(off + 10); const size = buf.readUInt32LE(off + 20);
      const nl = buf.readUInt16LE(off + 28); const el = buf.readUInt16LE(off + 30); const cl = buf.readUInt16LE(off + 32);
      const local = buf.readUInt32LE(off + 42);
      const name = buf.subarray(off + 46, off + 46 + nl).toString('utf8');
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
      if (start + size > buf.length) return null;
      const data = buf.subarray(start, start + size);
      out.set(name, method === 8 ? zlib.inflateRawSync(data) : Buffer.from(data));
      off += 46 + nl + el + cl;
    }
  } catch { return null; }
  return out;
}

/** a deterministic zip of { name -> Buffer } (deflated; fixed timestamps) */
function writeZipEntries(entries) {
  const local = []; const central = []; let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8'); const crc = crc32(data); const comp = zlib.deflateRawSync(data, { level: 6 });
    const head = Buffer.alloc(30);
    head.writeUInt32LE(0x04034b50, 0); head.writeUInt16LE(20, 4); head.writeUInt16LE(8, 8); head.writeUInt16LE(0x6000, 10); head.writeUInt16LE(0x5a21, 12);
    head.writeUInt32LE(crc, 14); head.writeUInt32LE(comp.length, 18); head.writeUInt32LE(data.length, 22); head.writeUInt16LE(nameBuf.length, 26);
    local.push(head, nameBuf, comp);
    const ent = Buffer.alloc(46);
    ent.writeUInt32LE(0x02014b50, 0); ent.writeUInt16LE(20, 4); ent.writeUInt16LE(20, 6); ent.writeUInt16LE(8, 10); ent.writeUInt16LE(0x6000, 12); ent.writeUInt16LE(0x5a21, 14);
    ent.writeUInt32LE(crc, 16); ent.writeUInt32LE(comp.length, 20); ent.writeUInt32LE(data.length, 24); ent.writeUInt16LE(nameBuf.length, 28); ent.writeUInt32LE(offset, 42);
    central.push(ent, nameBuf);
    offset += head.length + nameBuf.length + comp.length;
  }
  const dir = Buffer.concat(central); const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.size, 8); end.writeUInt16LE(entries.size, 10); end.writeUInt32LE(dir.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, dir, end]);
}

const textOf = (entries, name) => (entries.has(name) ? entries.get(name).toString('utf8') : null);
const relTagOf = (relsXml, id) => (String(relsXml || '').match(new RegExp(`<Relationship\\b[^>]*\\bId="${id.replace(/[^\w.-]/g, '')}"[^>]*/>`)) || [])[0] || null;
/** every relationship-bearing attribute (`r:embed`, `r:link`, `r:id`, `r:pict`, ...) of a part's XML that carries exactly this relationship id: [{ attr, index }] (empty = nothing references it) */
function relationshipAttrRefs(xml, id) {
  const out = []; const re = new RegExp(`\\b(r:[A-Za-z]+)="${id.replace(/[^\w.-]/g, '')}"`, 'g'); let m;
  while ((m = re.exec(xml))) out.push({ attr: m[1], index: m.index });
  return out;
}
/** the markup-compatibility fallbacks of a part: [{ start, end }] (`<mc:Fallback ...> ... </mc:Fallback>`, not nested) */
function fallbackSpans(xml) {
  const out = []; const re = /<mc:Fallback\b[^>]*>[\s\S]*?<\/mc:Fallback>/g; let m;
  while ((m = re.exec(xml))) out.push({ start: m.index, end: m.index + m[0].length });
  return out;
}
const imagePartsOf = names => ['word/document.xml', ...names.filter(n => /^word\/(header|footer)\d+\.xml$/.test(n)).sort()];

/** the part's blips in document order: [{ kind: 'link'|'embed'|null, rId, tag, index }] */
function blipsOf(xml) {
  const out = []; let m; BLIP.lastIndex = 0;
  while ((m = BLIP.exec(xml))) { const ref = m[0].match(BLIP_REF); out.push({ kind: ref ? (ref[1] === 'r:link' ? 'link' : 'embed') : null, rId: ref ? ref[2] : null, tag: m[0], index: m.index }); }
  return out;
}

/** the EXTERNAL image links the package carries, per part: [{ part, count }] -- what a restore would have to put back (a cheap, pure pre-check) */
function externalLinkedBlipCount(bytes) {
  const entries = readZipEntries(bytes); if (!entries) return null;
  let n = 0;
  for (const part of imagePartsOf([...entries.keys()])) {
    const xml = textOf(entries, part); const rels = textOf(entries, partRelsPath(part)); if (xml === null || rels === null) continue;
    const ext = new Map(imageRelationships(rels).filter(r => r.external).map(r => [r.id, r.target]));
    n += blipsOf(xml).filter(b => b.kind === 'link' && ext.has(b.rId)).length;
  }
  return n;
}

/**
 * -> { ok: true, bytes, restored, actions } | { ok: false, code, reason, restored: 0 }.
 * `code`: PRE_UNREADABLE | POST_UNREADABLE | BLIP_SEQUENCE_CHANGED | LINK_TARGET_CHANGED | NOTHING_TO_RESTORE | RELS_UNREADABLE
 */
function restoreLinkedImages({ preBytes, postBytes }) {
  const pre = readZipEntries(preBytes); const post = readZipEntries(postBytes);
  if (!pre) return { ok: false, code: 'PRE_UNREADABLE', reason: 'the pre-write package is not a readable zip', restored: 0 };
  if (!post) return { ok: false, code: 'POST_UNREADABLE', reason: 'the saved package is not a readable zip', restored: 0 };
  const edits = new Map(); const actions = []; let restored = 0;
  const removedMedia = new Set();
  for (const part of imagePartsOf([...post.keys()])) {
    const preXml = textOf(pre, part); const postXml = textOf(post, part);
    if (preXml === null || postXml === null) continue;
    const preRels = textOf(pre, partRelsPath(part)); const preBlips = blipsOf(preXml);
    if (preRels === null) { if (preBlips.some(b => b.kind === 'link')) return { ok: false, code: 'RELS_UNREADABLE', reason: `${part}: the pre-write relationships part is missing`, restored: 0 }; continue; }
    const preExternal = new Map(imageRelationships(preRels).filter(r => r.external).map(r => [r.id, r.target]));
    const wanted = preBlips.map(b => (b.kind === 'link' && preExternal.has(b.rId) ? { rId: b.rId, url: preExternal.get(b.rId) } : null));
    if (!wanted.some(Boolean)) continue;
    const postBlips = blipsOf(postXml);
    if (postBlips.length !== preBlips.length) return { ok: false, code: 'BLIP_SEQUENCE_CHANGED', reason: `${part}: the write changed the number of images (${preBlips.length} before, ${postBlips.length} after) -- the images cannot be matched, nothing was rewritten`, restored: 0 };
    const relsName = partRelsPath(part); let postRels = textOf(post, relsName);
    if (postRels === null) return { ok: false, code: 'RELS_UNREADABLE', reason: `${part}: the saved relationships part is missing`, restored: 0 };
    const taken = new Set((postRels.match(/\bId="([^"]*)"/g) || []).map(t => t.slice(4, -1)));
    const newIdFor = new Map(); const addRels = []; let xml = postXml; const droppedEmbedIds = new Set();
    for (let i = postBlips.length - 1; i >= 0; i -= 1) {
      const w = wanted[i]; if (!w) continue;
      const pb = postBlips[i];
      if (pb.kind === 'link') {
        const rt = relTagOf(postRels, pb.rId); const target = rt && (rt.match(/\bTarget="([^"]*)"/) || [])[1];
        if (rt && /TargetMode="External"/.test(rt) && target === w.url) continue; // already a link to the original target
        return { ok: false, code: 'LINK_TARGET_CHANGED', reason: `${part}: image ${i + 1} is still a link but not to its original target`, restored: 0 };
      }
      if (pb.kind !== 'embed') return { ok: false, code: 'BLIP_SEQUENCE_CHANGED', reason: `${part}: image ${i + 1} no longer carries a relationship id`, restored: 0 };
      let rid = newIdFor.get(w.rId);
      if (!rid) {
        rid = !taken.has(w.rId) ? w.rId : (() => { let n = 1; while (taken.has(`rIdLnk${n}`)) n += 1; return `rIdLnk${n}`; })();
        taken.add(rid); newIdFor.set(w.rId, rid);
        addRels.push(`<Relationship Id="${rid}" Type="${R_IMAGE}" Target="${w.url.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}" TargetMode="External"/>`);
      }
      xml = xml.slice(0, pb.index) + pb.tag.replace(BLIP_REF, `r:link="${rid}"`) + xml.slice(pb.index + pb.tag.length);
      droppedEmbedIds.add(pb.rId); restored += 1;
      actions.push({ part, image: i + 1, from: pb.rId, to: rid });
    }
    if (!addRels.length && !droppedEmbedIds.size) continue;
    // the embedded relationships nothing in this part references any more (and the media part, if no other relationship targets it)
    for (const id of droppedEmbedIds) {
      // GH #497 U2d: the saved part may reference the embedded relationship a SECOND time -- the document server writes a compatibility fallback (mc:AlternateContent / mc:Fallback, VML `v:imagedata r:id`)
      // next to the DrawingML picture. Those references are removed WITH the fallback (the Choice stays; a Fallback is optional in markup compatibility). A reference anywhere ELSE is not ours to rewrite:
      // the whole restore is refused, named (all-or-nothing), never a rel left behind half-referenced.
      const refs = relationshipAttrRefs(xml, id);
      if (refs.length) {
        const spans = fallbackSpans(xml);
        const outside = refs.filter(r => !spans.some(sp => r.index >= sp.start && r.index < sp.end));
        if (outside.length) return { ok: false, code: 'EMBED_REFERENCED_OUTSIDE_FALLBACK', reason: `${part}: the embedded relationship ${id} is also referenced by ${[...new Set(outside.map(r => r.attr))].join(', ')} outside an alternate-content fallback -- it cannot be rewritten, nothing was changed`, restored: 0 };
        const hit = spans.filter(sp => refs.some(r => r.index >= sp.start && r.index < sp.end)).sort((a, b) => b.start - a.start);
        for (const sp of hit) xml = xml.slice(0, sp.start) + xml.slice(sp.end);
        actions.push({ part, removedFallbackFor: id, referencedBy: [...new Set(refs.map(r => r.attr))], fallbacks: hit.length });
      }
      const tag = relTagOf(postRels, id); if (!tag) continue;
      postRels = postRels.replace(tag, '');
      const media = resolveMediaPartName((tag.match(/\bTarget="([^"]*)"/) || [])[1]);
      if (media && !/TargetMode="External"/.test(tag)) removedMedia.add(media);
    }
    postRels = postRels.replace('</Relationships>', `${addRels.join('')}</Relationships>`);
    edits.set(part, Buffer.from(xml, 'utf8')); edits.set(relsName, Buffer.from(postRels, 'utf8'));
  }
  if (!restored) return { ok: false, code: 'NOTHING_TO_RESTORE', reason: 'no linked image needed to be put back', restored: 0 };
  // a media part some OTHER relationship (any rels part of the package) still targets stays
  const out = new Map(post);
  for (const [n, b] of edits) out.set(n, b);
  for (const media of removedMedia) {
    const stillUsed = [...out.entries()].some(([n, b]) => /\.rels$/.test(n) && imageRelationships(b.toString('utf8')).some(r => !r.external && resolveMediaPartName(r.target) === media));
    if (!stillUsed) {
      out.delete(media); actions.push({ removedMedia: media });
      // the media part's own [Content_Types].xml Override (when the package declares one rather than a Default by extension)
      const ct = out.get('[Content_Types].xml');
      if (ct) { const next = ct.toString('utf8').replace(new RegExp(`<Override\\b[^>]*\\bPartName="/${media.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`), ''); if (next !== ct.toString('utf8')) { out.set('[Content_Types].xml', Buffer.from(next, 'utf8')); actions.push({ removedContentTypeOverride: media }); } }
    }
  }
  return { ok: true, bytes: writeZipEntries(out), restored, actions };
}

/**
 * GH #497 U2c: the package's own integrity around images: { orphanMedia: [media parts no relationship (of any rels part) targets], brokenInternalImageRels: [{ rels, id, target }] -- an internal image relationship whose
 * media part is not in the package }. null for a non-zip. The restore's read-back requires the restored package to add NO orphan and NO broken relationship over what the pre-write package already had.
 */
function imageIntegrity(bytes) {
  const entries = readZipEntries(bytes); if (!entries) return null;
  const broken = [];
  for (const [name, buf] of entries) {
    if (!/\.rels$/.test(name)) continue;
    for (const r of imageRelationships(buf.toString('utf8'))) {
      if (r.external) continue;
      const media = resolveMediaPartName(r.target);
      if (!media || !entries.has(media)) broken.push({ rels: name, id: r.id, target: r.target });
    }
  }
  // the SAME definition the independent stored reader uses (GH #497 U2d): a media part is USED iff a picture (`a:blip r:embed`) of an image-carrying part (document / header / footer) points,
  // through THAT part's own relationships, at it. A relationship that something else (a leftover fallback) still references does NOT make its media used.
  const used = new Set();
  for (const part of imagePartsOf([...entries.keys()])) {
    const xml = textOf(entries, part); const rels = textOf(entries, partRelsPath(part)); if (xml === null || rels === null) continue;
    const internal = new Map(imageRelationships(rels).filter(r => !r.external).map(r => [r.id, resolveMediaPartName(r.target)]));
    for (const b of blipsOf(xml)) if (b.kind === 'embed' && internal.has(b.rId)) used.add(internal.get(b.rId));
  }
  return { orphanMedia: [...entries.keys()].filter(n => n.startsWith('word/media/') && !used.has(n)).sort(), brokenInternalImageRels: broken };
}

module.exports = { restoreLinkedImages, externalLinkedBlipCount, imageIntegrity, readZipEntries, writeZipEntries, crc32 };
