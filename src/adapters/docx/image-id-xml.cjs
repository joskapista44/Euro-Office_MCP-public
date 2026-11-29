'use strict';

/**
 * Structured image addressing: the STRUCTURED IMAGE IDENTIFIER -- the STORED `wp:docPr@id` of an image + the part it lives in, read from the saved package. LIVE-measured premises (the image-id technique probe test/live/docx-7cc5eb0d-image-id-probe.live.cjs, prod DS):
 *   - the id is UNIQUE across the parts of a package (body, headers) and within a part, and no id is missing;
 *   - it is STABLE across a no-op save, a resize and a DELETE of another image, but an image INSERTED BEFORE it RENUMBERS the later body images (the engine numbers in document order at every save): an id is valid for ONE document STATE,
 *     not for ever -- so the read also returns an `anchor` (a fingerprint of the id map) and a write that carries it refuses a changed state, named;
 *   - the live <-> stored join is (part, n-th image of the part) in document order; the extents agree within rounding (live 799999 / 299999.00000000006 vs stored 800000 / 300000 -- hence the +-2 EMU tolerance, a CONFIRMATION, not the key).
 * The id string is `<part>#<docPrId>` with the read_images row's own part label (`body` | `header:<section>:<default|title|even>` | `footer:...`), e.g. `body#4`, `header:0:default#1`.
 * Pure functions, no I/O: the caller hands in the saved package's document.xml, its relationships and a part reader. A part / row this cannot join is a NAMED gap, never a guessed id.
 * NAMED, NOT COVERED: group-shape children and shapes / charts (other families -- they are filtered out by the first drawing marker, the SAME discipline as image-shape-zorder-xml.cjs), floating images inside a text box (a nested drawing is not top-level),
 * and a part whose live rows and stored drawings differ in count (every row of that part gets the gap).
 */

const { storedHfRoles } = require('./hf-paragraphs-stored-xml.cjs');
const { createHash } = require('node:crypto');

const ID_RE = /^(body|(?:header|footer):\d+:(?:default|title|even))#(\d+)$/;
const ANCHOR_RE = /^[0-9a-f]{16}$/;
// the SAME grammar for the tool schema, in the grammar-safe subset the served schemas keep (no `(?` group modifier, no escape outside a class -- test/static/tool-schema-patterns-anchored.test.cjs)
const ID_SCHEMA_PATTERN = '^(body|(header|footer):[0-9]+:(default|title|even))#[0-9]+$';
const EMU_TOLERANCE = 2;
const near = (a, b) => typeof a === 'number' && typeof b === 'number' && Number.isFinite(a) && Number.isFinite(b) && Math.abs(a - b) <= EMU_TOLERANCE;

/** the family of a drawing from the FIRST marker of its own body (a nested drawing inside a text box is a later marker) */
function familyOf(body) { const m = /<(pic:pic|wps:wsp|wpg:wgp|c:chart)(?=[\s/>])/.exec(body); return !m ? null : (m[1] === 'pic:pic' ? 'image' : m[1] === 'wpg:wgp' ? 'group' : 'other'); }

/** the TOP-LEVEL <wp:inline> / <wp:anchor> drawings of ONE part, depth-counted (a drawing nested in another's text box is not top-level), in DOCUMENT order, each { family, cx, cy, id, name } */
function topLevelDrawings(partXml) {
  const text = String(partXml || '').replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, '');
  const out = []; let depth = 0; let start = -1;
  for (const m of text.matchAll(/<wp:(inline|anchor)(?=[\s>])[^>]*>|<\/wp:(inline|anchor)>/g)) {
    if (m[0].startsWith('</')) { depth -= 1; if (depth === 0 && start >= 0) { const body = text.slice(start, m.index); out.push(parse(body)); start = -1; } if (depth < 0) depth = 0; } else { if (depth === 0) start = m.index + m[0].length; depth += 1; }
  }
  return out;
  function parse(body) {
    const e = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(body); const dp = /<wp:docPr\b([^>]*)\/?>/.exec(body);
    const at = n => { const x = dp ? new RegExp(`\\b${n}="([^"]*)"`).exec(dp[1]) : null; return x ? x[1] : null; };
    return { family: familyOf(body), cx: e ? Number(e[1]) : null, cy: e ? Number(e[2]) : null, id: at('id'), name: at('name') };
  }
}

/** -> { parts: { label: [{ id, cx, cy, name }] | null } } -- the IMAGES (family 'image') of the body and of every header / footer part, by the read_images row's own part label; a part that cannot be read is null (named). { parts: null, reason } when the package cannot be read at all */
function storedImageParts(documentXml, relsXml, readPart) {
  if (typeof documentXml !== 'string' || !documentXml) return { parts: null, reason: 'document-xml-unreadable' };
  const imagesOf = xml => topLevelDrawings(xml).filter(d => d.family === 'image').map(({ id, cx, cy, name }) => ({ id, cx, cy, name }));
  const parts = { body: imagesOf(documentXml) };
  const roles = storedHfRoles(documentXml, relsXml);
  if (!roles.roles) return { parts, reason: `${roles.reason}: header / footer parts unmapped` , hfUnmapped: true };
  for (const r of roles.roles) {
    const [s, kind, variant] = r.role.split('.'); const label = `${kind}:${s.slice(1)}:${variant}`;
    const xml = r.target ? readPart(r.target) : null; parts[label] = typeof xml === 'string' ? imagesOf(xml) : null;
  }
  return { parts };
}

/** the fingerprint of the id map of a state: 16 hex of sha256 over [label, [id, cx, cy] ...] in label order -- changes when an image is added / removed / renumbered / resized */
function anchorOf(parts) {
  const norm = Object.keys(parts).sort().map(k => [k, parts[k] === null ? null : parts[k].map(d => [d.id, d.cx, d.cy])]);
  return createHash('sha256').update(JSON.stringify(norm)).digest('hex').slice(0, 16);
}
const imageIdOf = (label, id) => `${label}#${id}`;
function parseImageId(s) { const m = typeof s === 'string' ? ID_RE.exec(s) : null; return m ? { part: m[1], id: m[2] } : null; }

/**
 * the READ side: attaches `imageId` to every read_images row from the stored package, by (part label, n-th row of the part in `index` order) with the extent as confirmation. A row this cannot join gets `imageId: null` and
 * `imageIdGap` (a NAMED reason), never a guessed id. -> { rows, anchor, reconciled (every row got an id), reason (first gap | null), count (rows with an id) }
 */
function attachImageIds(rows, stored) {
  if (!Array.isArray(rows)) return { rows, anchor: null, reconciled: false, reason: 'images-unread', count: 0 };
  // no stored package at all: the rows stay EXACTLY as the live read gave them (no per-row key appears); the document-level record names why -- a gap on EVERY row would change the row shape of a read that never had the package
  if (!stored || !stored.parts) return { rows, anchor: null, reconciled: false, reason: `stored-read-unavailable: ${(stored && stored.reason) || 'no stored package'}`, count: 0 };
  const out = rows.map(r => ({ ...r })); let first = null; let count = 0;
  const byPart = {}; out.forEach((r, i) => { if (typeof r.part === 'string' && !r.part.startsWith('UNOBSERVABLE:')) (byPart[r.part] = byPart[r.part] || []).push(i); else { r.imageId = null; r.imageIdGap = 'image-id-part-unknown'; first = first || r.imageIdGap; } });
  for (const [label, idxs] of Object.entries(byPart)) {
    idxs.sort((a, b) => out[a].index - out[b].index); const list = stored.parts[label];
    const gap = reason => idxs.forEach(i => { out[i].imageId = null; out[i].imageIdGap = reason; first = first || reason; });
    if (list === undefined) { gap(`image-id-part-not-in-package:${label}`); continue; }
    if (list === null) { gap(`image-id-part-unreadable:${label}`); continue; }
    if (list.length !== idxs.length) { gap(`image-id-count-differs:${label}:live=${idxs.length},stored=${list.length}`); continue; }
    const ids = list.map(d => d.id); if (ids.some(v => v === null) || new Set(ids).size !== ids.length) { gap(`image-id-not-unique-in-part:${label}`); continue; }
    idxs.forEach((i, k) => { const s = list[k]; if (!near(out[i].widthEmu, s.cx) || !near(out[i].heightEmu, s.cy)) { out[i].imageId = null; out[i].imageIdGap = `image-id-extent-differs:${label}#${k}`; first = first || out[i].imageIdGap; } else { out[i].imageId = imageIdOf(label, s.id); count += 1; } });
  }
  return { rows: out, anchor: anchorOf(stored.parts), reconciled: first === null, reason: first, count };
}

/**
 * the WRITE side: `imageId` (+ optional `idAnchor`) against the saved package the write starts from -> { ok: true, ref: { imageId, part, nth, count, docPrId, cx, cy, anchor } } | { ok: false, reason }.
 * The anchor, when given, must be the current one (a changed state is refused, named -- the id might now point to another image). Without an anchor the id is resolved against the CURRENT state.
 */
function resolveImageId(stored, imageId, idAnchor) {
  const p = parseImageId(imageId); if (!p) return { ok: false, reason: 'image-id-malformed' };
  if (!stored || !stored.parts) return { ok: false, reason: `image-id-stored-read-unavailable: ${(stored && stored.reason) || 'no stored package'}` };
  const list = stored.parts[p.part];
  if (list === undefined) return { ok: false, reason: `image-id-part-not-in-package:${p.part}` };
  if (list === null) return { ok: false, reason: `image-id-part-unreadable:${p.part}` };
  const anchor = anchorOf(stored.parts);
  if (idAnchor !== undefined && idAnchor !== anchor) return { ok: false, reason: `image-id-anchor-stale: the document state changed since the id was read (read ${idAnchor}, now ${anchor}) -- read_images again`, anchor };
  const hits = list.map((d, nth) => ({ d, nth })).filter(x => x.d.id === p.id);
  if (hits.length === 0) return { ok: false, reason: `image-id-unknown:${imageId}`, anchor };
  if (hits.length > 1) return { ok: false, reason: `image-id-not-unique-in-part:${imageId}`, anchor };
  const { d, nth } = hits[0];
  return { ok: true, ref: { imageId, part: p.part, nth, count: list.length, docPrId: p.id, cx: d.cx, cy: d.cy, anchor } };
}

module.exports = { topLevelDrawings, storedImageParts, anchorOf, imageIdOf, parseImageId, attachImageIds, resolveImageId, near, ID_RE, ID_SCHEMA_PATTERN, ANCHOR_RE, EMU_TOLERANCE };
