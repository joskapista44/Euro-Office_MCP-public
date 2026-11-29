'use strict';

const zlib = require('node:zlib');

/**
 * GH #429: a single named part's own text out of a full OOXML zip package.
 * Ported from the SAME proven algorithm every LIVE harness's own unzip() already uses
 * (test/live/docx-rich-probe.live.cjs), now as product code -- this is the first product-code
 * caller of a package-level part extraction (the docx adapter's enrichObservation, for
 * read_core_properties only). null when the entry does not exist or the bytes are not a readable
 * zip -- never a thrown error for a malformed package.
 */
function extractZipEntry(buf, name) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) return null;
  let eocd = -1;
  for (let i = buf.length - 22; i >= 0; i -= 1) { if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) return null;
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  for (let k = 0; k < count; k += 1) {
    if (off + 46 > buf.length || buf.readUInt32LE(off) !== 0x02014b50) return null;
    const method = buf.readUInt16LE(off + 10);
    const size = buf.readUInt32LE(off + 20);
    const nl = buf.readUInt16LE(off + 28);
    const el = buf.readUInt16LE(off + 30);
    const cl = buf.readUInt16LE(off + 32);
    const local = buf.readUInt32LE(off + 42);
    const entryName = buf.subarray(off + 46, off + 46 + nl).toString('utf8');
    if (entryName === name) {
      if (local + 30 > buf.length) return null;
      const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
      if (start + size > buf.length) return null;
      const data = buf.subarray(start, start + size);
      try { return (method === 8 ? zlib.inflateRawSync(data) : data).toString('utf8'); } catch { return null; }
    }
    off += 46 + nl + el + cl;
  }
  return null;
}

const { unescapeXmlString: unescapeXml } = require('../../shared/xml-entities.cjs');
const coreFieldOf = (xml, localName) => {
  const m = String(xml || '').match(new RegExp(`<[\\w.]*:?${localName}\\b[^>]*>([\\s\\S]*?)<\\/[\\w.]*:?${localName}>`));
  return m ? unescapeXml(m[1]) : null;
};

/** docProps/core.xml's own text -> { title, subject, keywords, creator, lastModifiedBy, created,
 * modified }, each the measured string or null (the field is absent from the XML -- never
 * substituted with an empty string, which would be indistinguishable from an intentionally
 * cleared field). */
function parseCoreXml(xml) {
  return {
    title: coreFieldOf(xml, 'title'),
    subject: coreFieldOf(xml, 'subject'),
    keywords: coreFieldOf(xml, 'keywords'),
    creator: coreFieldOf(xml, 'creator'),
    lastModifiedBy: coreFieldOf(xml, 'lastModifiedBy'),
    created: coreFieldOf(xml, 'created'),
    modified: coreFieldOf(xml, 'modified'),
  };
}

module.exports = { extractZipEntry, parseCoreXml };
