'use strict';

/**
 * GH #485 U2: a pure, package-level read of a DOCX part's image relationships -- the ONE piece of
 * information the live DS session itself cannot report (docx-images-read.cjs's own ApiDrawing.
 * ToJSON() projection carries `blipFill.rasterImageId`, an engine-internal raster-cache key, never a
 * relationship id or a Target/TargetMode; source-read, zero other field on that projection carries
 * link info either). The DS resolves an externally-linked image on open and re-embeds it on save
 * (observed behaviour, GH #485 U1 LIVE), so by the time any live API call can run, the distinction
 * between "linked" and "embedded" has already left the live document model -- the ONLY place it is
 * still readable is the RAW package's own relationships part, read independently of any DS session
 * (the SAME package-level reads core-xml.cjs's `extractZipEntry`/`parseCoreXml` already perform for
 * read_core_properties/read_note_numbering -- this module sits next to it, as its own file, rather
 * than growing core-xml.cjs with an unrelated concern).
 *
 * Lives in the adapter tree because it is a PURE parse (no I/O): the package FETCH itself happens in
 * the server layer (read-tools.cjs / docx-write-tools.cjs), exactly where read_core_properties' own
 * `corePropertiesSource.readPackage()` call already lives -- test/static/docx-adapter-boundary.
 * test.cjs's `transport-backdoor` rule forbids a package fetch from inside the adapter tree, not a
 * parse function over bytes the caller already holds.
 */

const IMAGE_RELATIONSHIP_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

/**
 * Every `<Relationship>` in a rels part's XML whose `Type` is the image relationship type --
 * `{ id, target, external }[]`, in document order. `external` is `TargetMode="External"` on that
 * SAME tag (ECMA-376 part 1, 9.3: a relationship with no `TargetMode` attribute, or any value other
 * than "External", is internal/embedded by definition). A tag this regex cannot read at all (not a
 * single self-closing `<Relationship .../>`, or missing its own `Id`) is simply not included --
 * never a guessed/partial entry. Returns `[]` for `''`/`null`/a rels part that names no image
 * relationship at all -- never throws.
 */
function imageRelationships(relsXml) {
  const tags = String(relsXml || '').match(/<Relationship\b[^>]*\/>/g) || [];
  const out = [];
  for (const tag of tags) {
    if (tag.indexOf(`Type="${IMAGE_RELATIONSHIP_TYPE}"`) === -1) continue;
    const id = (tag.match(/\bId="([^"]*)"/) || [])[1] || null;
    if (!id) continue;
    const target = (tag.match(/\bTarget="([^"]*)"/) || [])[1] || null;
    out.push({ id, target, external: /\bTargetMode="External"/.test(tag) });
  }
  return out;
}

/**
 * An internal (`r:embed`) image relationship's own `Target` -> the full in-package entry name a
 * same-named `zipEntryExists` lookup needs. A rels part's `Target` is defined RELATIVE to the
 * directory of the part that OWNS the rels file (ECMA-376 part 1, 9.3); `word/_rels/document.xml.
 * rels` owns `word/document.xml`, so its own base directory is always `word/`. A `Target` that is
 * already package-absolute (starts with `/`) is returned with the leading slash stripped instead
 * (no base join) -- the one other form ECMA-376 allows. `null` for anything not a non-empty string.
 */
function resolveMediaPartName(target) {
  if (typeof target !== 'string' || target === '') return null;
  return target.startsWith('/') ? target.slice(1) : `word/${target}`;
}

/**
 * True iff an entry named exactly `name` exists in `buf`'s own OOXML (zip) central directory --
 * existence only, the entry's own bytes are never read or decompressed (the SAME central-directory
 * walk core-xml.cjs's own `extractZipEntry` already performs to LOCATE an entry, stopped here before
 * the decompression step that function needs for extraction, since this caller only ever asks "is a
 * media part there", never "what does it contain" -- a multi-megabyte image part costs nothing here
 * beyond its own directory-entry read). `false` for anything that is not a readable zip at all
 * (truncated buffer, missing/corrupt End-Of-Central-Directory or a central-directory entry that does
 * not itself start with the expected signature) -- never a thrown error.
 */
function zipEntryExists(buf, name) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) return false;
  let eocd = -1;
  for (let i = buf.length - 22; i >= 0; i -= 1) { if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) return false;
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  for (let k = 0; k < count; k += 1) {
    if (off + 46 > buf.length || buf.readUInt32LE(off) !== 0x02014b50) return false;
    const nl = buf.readUInt16LE(off + 28);
    const el = buf.readUInt16LE(off + 30);
    const cl = buf.readUInt16LE(off + 32);
    if (buf.subarray(off + 46, off + 46 + nl).toString('utf8') === name) return true;
    off += 46 + nl + el + cl;
  }
  return false;
}

/**
 * GH #485 U2d: every rId an
 * `<a:blip r:embed="...">` or `<a:blip r:link="...">` references in a WordprocessingML part's own
 * XML, in order, WITH DUPLICATES -- the caller counts IMAGES (how many blips point at a given
 * relationship), never distinct relationships. The U2 loss-check counted relationships, and the
 * LIVE run found the DS collapses several external relationships that share the SAME target URL
 * onto ONE internal relationship on save (three blips, one now-shared rId) -- a relationship-count
 * of 1 undercounted the user-visible loss (three images, not one). The SAME two-attribute match
 * `docx-gh374-linked-image-probe.live.cjs`'s own `blipInParagraph` already uses for a single blip,
 * generalised to every blip in the given XML. Returns `[]` for `''`/`null`/a part with no blip at
 * all -- never throws.
 */
function blipRelationshipIds(xml) {
  const out = [];
  const re = /<a:blip\b[^>]*\b(?:r:embed|r:link)="([^"]*)"/g;
  const s = String(xml || '');
  let m;
  while ((m = re.exec(s))) out.push(m[1]);
  return out;
}

/**
 * GH #485 U2d: every entry name in `buf`'s own OOXML (zip) central directory -- the SAME
 * central-directory walk `zipEntryExists` above already performs, collecting every name instead of
 * stopping at the first match (needed to discover which header/footer parts a package actually
 * has, since that set varies per document and is never guessed). `[]` for anything that is not a
 * readable zip at all -- never a thrown error, the SAME discipline `zipEntryExists` already follows.
 */
function zipEntryNames(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) return [];
  let eocd = -1;
  for (let i = buf.length - 22; i >= 0; i -= 1) { if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) return [];
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  const names = [];
  for (let k = 0; k < count; k += 1) {
    if (off + 46 > buf.length || buf.readUInt32LE(off) !== 0x02014b50) return names;
    const nl = buf.readUInt16LE(off + 28);
    const el = buf.readUInt16LE(off + 30);
    const cl = buf.readUInt16LE(off + 32);
    names.push(buf.subarray(off + 46, off + 46 + nl).toString('utf8'));
    off += 46 + nl + el + cl;
  }
  return names;
}

/**
 * GH #485 U2d: a WordprocessingML part's own name -> the package-relative path of ITS OWN rels
 * part (`word/document.xml` -> `word/_rels/document.xml.rels`, `word/header1.xml` ->
 * `word/_rels/header1.xml.rels`) -- every part's relationship ids live in their OWN rels file,
 * a SEPARATE id namespace per part (ECMA-376 part 1, 9.3): a header's `rId3` and the document's
 * own `rId3` name unrelated relationships, so a blip's rId is only ever resolved against the rels
 * file of the SAME part that carries the blip. `null` for a part name with no `/` in it (not a
 * package-rooted path, never a guessed rels location).
 */
function partRelsPath(partName) {
  const slash = typeof partName === 'string' ? partName.lastIndexOf('/') : -1;
  if (slash < 0) return null;
  return `${partName.slice(0, slash)}/_rels/${partName.slice(slash + 1)}.rels`;
}

module.exports = { IMAGE_RELATIONSHIP_TYPE, imageRelationships, resolveMediaPartName, zipEntryExists, blipRelationshipIds, zipEntryNames, partRelsPath };
