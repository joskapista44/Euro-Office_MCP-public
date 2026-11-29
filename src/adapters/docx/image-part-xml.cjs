'use strict';

/**
 * GH #466 U1-G9: the STORED side of the part-addressed image size / position write (set_image_size / set_image_position with selector.part = body | header | footer + section + kind).
 * The image of a header / footer part lives in its OWN part (word/headerN.xml / footerN.xml), the body image in word/document.xml -- the SAVED package is the proof that ONLY the addressed part
 * changed and that its image holds the requested extent / position. Pure, no I/O.
 *
 * part name: the section's sectPr names its header / footer parts by r:id (w:headerReference / w:footerReference w:type="default|first|even"), word/_rels/document.xml.rels maps the id to the part.
 * The product's `title` variant is OOXML `first`. A section WITHOUT its own reference of that kind (it inherits the previous section's) is NOT mapped -- named, never guessed.
 */

const VARIANT_OF = Object.freeze({ default: 'default', title: 'first', even: 'even' });
const sha256Of = require('node:crypto').createHash;
const shaOf = text => sha256Of('sha256').update(Buffer.from(String(text))).digest('hex');

/** every <wp:inline> / <wp:anchor> drawing of a part: { kind, cx, cy, posH, posV } -- pos = { relativeFrom, posOffset | align } | null */
function storedPartImages(xml) {
  const pos = (body, axis) => {
    const m = new RegExp(`<wp:position${axis}\\b[^>]*\\brelativeFrom="(\\w+)"[^>]*>\\s*(?:<wp:posOffset>(-?\\d+)</wp:posOffset>|<wp:align>(\\w+)</wp:align>)`).exec(body);
    return m ? { relativeFrom: m[1], ...(m[2] !== undefined ? { posOffset: Number(m[2]) } : { align: m[3] }) } : null;
  };
  const out = [];
  for (const m of String(xml || '').matchAll(/<wp:(inline|anchor)\b[^>]*>([\s\S]*?)<\/wp:\1>/g)) {
    const e = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(m[2]);
    out.push({ kind: m[1], cx: e ? Number(e[1]) : null, cy: e ? Number(e[2]) : null, posH: pos(m[2], 'H'), posV: pos(m[2], 'V') });
  }
  return out;
}

/** { [name]: { sha, images } } of the content parts of a package (parts = { name: xmlText }) */
function partCensus(parts) { return Object.fromEntries(Object.keys(parts).sort().map(n => [n, { sha: shaOf(parts[n]), images: storedPartImages(parts[n]) }])); }

/** the zip entry name of the addressed part: 'word/document.xml' for body; for header / footer the section's own reference of that kind, via the rels; { name } | { reason } */
function partNameOf(documentXml, relsXml, part, section, kind) {
  if (part === 'body') return { name: 'word/document.xml' };
  if (part !== 'header' && part !== 'footer') return { reason: 'part-unknown' };
  const variant = VARIANT_OF[kind]; if (!variant) return { reason: 'kind-unknown' };
  const sects = [...String(documentXml || '').matchAll(/<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/g)].map(m => m[1]);
  if (!Number.isInteger(section) || section < 0 || section >= sects.length) return { reason: 'section-not-found', sectionCount: sects.length };
  const ref = new RegExp(`<w:${part}Reference\\b[^>]*\\bw:type="${variant}"[^>]*\\br:id="([^"]+)"|<w:${part}Reference\\b[^>]*\\br:id="([^"]+)"[^>]*\\bw:type="${variant}"`).exec(sects[section]);
  if (!ref) return { reason: 'section-has-no-own-reference-of-that-kind', sectionCount: sects.length };
  const id = ref[1] || ref[2];
  const rel = [...String(relsXml || '').matchAll(/<Relationship\b[^>]*>/g)].map(m => m[0]).find(r => new RegExp(`\\bId="${id}"`).test(r));
  const target = rel && /\bTarget="([^"]+)"/.exec(rel);
  if (!target) return { reason: 'relationship-not-found' };
  return { name: `word/${target[1].replace(/^\/?(word\/)?/, '')}` };
}

const near = (a, b) => typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1;
const axisOf = (rel, align, offset) => ({ relativeFrom: rel, ...(align !== null && align !== undefined ? { align } : { posOffset: offset }) });
const axisEq = (got, want) => !!got && got.relativeFrom === want.relativeFrom && (want.align !== undefined ? got.align === want.align : (got.align === undefined && near(got.posOffset, want.posOffset)));

/**
 * VERIFIED | MISMATCH | NOT_MEASURED. `job` = { partName, what: 'size' | 'position', want, target: { widthEmu, heightEmu } (the target image's extent: AFTER the write for a size step, the unchanged one for a position step) }.
 * ONLY `partName` may differ between before and after; its image of the target extent holds the wanted size / position; the target part's OTHER images are unchanged. `stored` = the readback values from the saved part.
 */
function storedImagePartVerify(job, before, after) {
  if (!before || !after) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-package-unreadable', stored: null };
  if (!job.partName) return { status: 'NOT_MEASURED', mismatches: [], failureReason: job.partReason || 'part-not-mapped', stored: null };
  const t = job.target; if (!t || typeof t.widthEmu !== 'number' || typeof t.heightEmu !== 'number') return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'target-extent-unknown', stored: null };
  const names = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort();
  const changed = names.filter(n => !before[n] || !after[n] || before[n].sha !== after[n].sha);
  const mismatches = [];
  const others = changed.filter(n => n !== job.partName);
  if (others.length) mismatches.push({ part: 'other-part-changed', want: `only ${job.partName}`, have: others });
  const imgs = ((after[job.partName] || {}).images || []);
  const hit = imgs.filter(i => near(i.cx, t.widthEmu) && near(i.cy, t.heightEmu));
  if (job.what === 'size') {
    const beforeHits = (((before[job.partName] || {}).images) || []).filter(i => near(i.cx, t.widthEmu) && near(i.cy, t.heightEmu)).length;
    if (hit.length === 0) mismatches.push({ part: 'target-image', want: `${t.widthEmu}x${t.heightEmu}`, have: imgs.map(i => `${i.cx}x${i.cy}`) });
    else if (!changed.includes(job.partName) && beforeHits === 0) mismatches.push({ part: 'target-image-not-changed', want: 'a changed part', have: 'unchanged' });
    return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: hit[0] ? { widthEmu: hit[0].cx, heightEmu: hit[0].cy } : null };
  }
  const w = job.want; const h = axisOf(w.hRel, w.hAlign, w.hOffsetEmu); const v = axisOf(w.vRel, w.vAlign, w.vOffsetEmu);
  const anchored = hit.filter(i => i.kind === 'anchor');
  if (anchored.length === 0) mismatches.push({ part: 'target-image', want: `an anchor of ${t.widthEmu}x${t.heightEmu}`, have: imgs.map(i => `${i.kind}:${i.cx}x${i.cy}`) });
  else {
    const ok = anchored.find(i => axisEq(i.posH, h) && axisEq(i.posV, v));
    if (!ok) mismatches.push({ part: 'target-position', want: { posH: h, posV: v }, have: anchored.map(i => ({ posH: i.posH, posV: i.posV })) });
  }
  const s = anchored[0];
  const stored = s ? { hRel: s.posH ? s.posH.relativeFrom : null, hAlign: s.posH && s.posH.align !== undefined ? s.posH.align : null, hOffset: s.posH && s.posH.posOffset !== undefined ? s.posH.posOffset : null, vRel: s.posV ? s.posV.relativeFrom : null, vAlign: s.posV && s.posV.align !== undefined ? s.posV.align : null, vOffset: s.posV && s.posV.posOffset !== undefined ? s.posV.posOffset : null } : null;
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored };
}

module.exports = { storedPartImages, partCensus, partNameOf, storedImagePartVerify, VARIANT_OF };
