'use strict';

/**
 * GH #446 U2: the drawing-GROUP hierarchy and member identity, read from the STORED word/document.xml (pure, read-only, no editor session).
 *
 * WHY the stored package: the engine's own view of a group's members is NOT usable as the read (GH #446 U1, LIVE: the member transform comes in the engine's own mm-like unit, no member docPr id, the nested
 * hierarchy only through the raw spTree). The stored `wpg:wgp` carries the group transform (`a:xfrm` off / ext / chOff / chExt), every member's `cNvPr` id / name, the order and the nesting -- the measure.
 *
 * `storedGroups(documentXml)` -> { groups: [{ index, container, bodyIndex, paragraph, anchorKind, docPrId, name, ext, transform, members: [...], gap? }] }
 *   member: { path ("0", "2.0"), kind 'shape' | 'image' | 'group' | 'other', docPrId, name, text, childRect, pageRect, transform? (a nested group's own child space) }
 *   childRect = the member's own off / ext in its PARENT group's child coordinate space (EMU, as stored); pageRect = the same rectangle composed up to the TOP group's own transform (origin = the top group's `a:off`, scale = ext / chExt at
 *   every level, nested groups composed). NAMED limit: for an inline group the absolute page position is NOT in the group transform (it follows the layout) -- pageRect is in the top group's transform, never a page coordinate.
 *   A group whose transform is unreadable / degenerate keeps its members' childRect and gets `gap` (pageRect null on every member): a NAMED gap on that group, never a guess.
 * `attachGroupPaths(rows, stored)` -> the read_images `groupShapeImages` rows plus `groupIndex` / `groupPath` (the member path of the image in `groups[groupIndex].members`) or a named `groupPathGap` -- joined by the body element index
 *   + the paragraph text + the raw-spTree position (`groupChildIndex`), and ONLY when the stored member at that position is an image (fail closed otherwise).
 */

const { decodeXmlEntities: decode } = require('../../shared/xml-entities.cjs');
const attrsOf = s => { const o = {}; for (const m of String(s || '').matchAll(/([A-Za-z:]+)="([^"]*)"/g)) o[m[1]] = m[2]; return o; };
const numOrNull = v => (v === undefined || v === null || v === '' || !/^-?\d+(\.\d+)?$/.test(String(v).trim()) ? null : Number(v));
const pairOf = (xml, tag, a, b) => { const m = String(xml).match(new RegExp(`<a:${tag}\\b([^>]*?)\\/?>`)); if (!m) return null; const at = attrsOf(m[1]); const x = numOrNull(at[a]); const y = numOrNull(at[b]); return x === null || y === null ? null : [x, y]; };
function xfrmOf(xml) {
  const x = (String(xml).match(/<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/) || [''])[0];
  if (!x) return null;
  return { off: pairOf(x, 'off', 'x', 'y'), ext: pairOf(x, 'ext', 'cx', 'cy'), chOff: pairOf(x, 'chOff', 'x', 'y'), chExt: pairOf(x, 'chExt', 'cx', 'cy') };
}
const textOfPara = p => [...String(p).matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(m => decode(m[1])).join('');
const MEMBER_TAGS = ['wps:wsp', 'pic:pic', 'wpg:grpSp', 'wpg:graphicFrame', 'wpg:contentPart'];

/** the end offset (exclusive) of the element opened at `start` (tag `t`), a depth walk over the SAME tag name; -1 when it never closes */
function elementEnd(s, start, t) {
  const open = new RegExp(`<${t}\\b[^>]*?(\\/?)>`, 'g'); const close = new RegExp(`</${t}>`, 'g');
  open.lastIndex = start; const first = open.exec(s);
  if (!first || first.index !== start) return -1;
  if (first[1] === '/') return start + first[0].length;
  let depth = 1; let from = start + first[0].length;
  for (;;) {
    open.lastIndex = from; close.lastIndex = from;
    const o = open.exec(s); const c = close.exec(s);
    if (!c) return -1;
    if (o && o.index < c.index) { if (o[1] !== '/') depth += 1; from = o.index + o[0].length; } else { depth -= 1; from = c.index + c[0].length; if (depth === 0) return from; }
  }
}

function memberIdentity(frag, kind) {
  const nv = frag.match(kind === 'image' ? /<pic:cNvPr\b([^>]*?)\/?>/ : (kind === 'group' ? /<wpg:cNvPr\b([^>]*?)\/?>/ : /<wps:cNvPr\b([^>]*?)\/?>/));
  const a = nv ? attrsOf(nv[1]) : {};
  return { docPrId: numOrNull(a.id), name: a.name === undefined ? null : decode(a.name) };
}
function firstParagraphText(frag) {
  const m = String(frag).match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/);
  return m ? textOfPara(m[0]) : null;
}

/** ONE group element (from `<wpg:wgp` / `<wpg:grpSp` to its close) -> { transform, members:[raw members, nested] } (the rectangles are composed afterwards) */
function parseGroup(frag) {
  const open = frag.match(/^<wpg:(?:wgp|grpSp)\b[^>]*>/);
  const bodyStart = open ? open[0].length : 0;
  const grpSpPr = (frag.match(/<wpg:grpSpPr\b[\s\S]*?<\/wpg:grpSpPr>/) || [''])[0];
  const out = { transform: xfrmOf(grpSpPr), members: [], unparseable: false };
  const re = new RegExp(`<(${MEMBER_TAGS.join('|')})\\b`, 'g'); re.lastIndex = bodyStart; let m;
  while ((m = re.exec(frag))) {
    const t = m[1]; const end = elementEnd(frag, m.index, t);
    if (end < 0) { out.unparseable = true; break; }
    const piece = frag.slice(m.index, end);
    if (t === 'wpg:grpSp') { const g = parseGroup(piece); out.members.push({ kind: 'group', ...memberIdentity(piece, 'group'), text: null, transform: g.transform, childRect: g.transform && g.transform.off && g.transform.ext ? { off: g.transform.off, ext: g.transform.ext } : null, members: g.members }); if (g.unparseable) out.unparseable = true; }
    else {
      const kind = t === 'pic:pic' ? 'image' : (t === 'wps:wsp' ? 'shape' : 'other');
      const x = xfrmOf(piece);
      out.members.push({ kind, ...(kind === 'other' ? { docPrId: null, name: null } : memberIdentity(piece, kind)), text: kind === 'shape' ? firstParagraphText(piece) : null, childRect: x && x.off && x.ext ? { off: x.off, ext: x.ext } : null });
    }
    re.lastIndex = end;
  }
  return out;
}

const validTransform = f => !!f && !!f.off && !!f.ext && !!f.chOff && !!f.chExt && f.chExt[0] > 0 && f.chExt[1] > 0;
/** compose each member's rectangle up to the TOP group's frame (origin = the top group's own `a:off`); a member rect is { off, ext }; a nested group's children are composed through ITS frame on top of the parent's scale */
function composed(members, tf, origin, path) {
  const sx = tf.ext[0] / tf.chExt[0]; const sy = tf.ext[1] / tf.chExt[1];
  return members.map((m, i) => {
    const p = path === '' ? String(i) : `${path}.${i}`;
    const base = { path: p, kind: m.kind, docPrId: m.docPrId, name: m.name, text: m.text, childRect: m.childRect };
    if (!m.childRect) return { ...base, pageRect: null, ...(m.kind === 'group' ? { transform: m.transform || null, members: composed(m.members, { off: [0, 0], ext: [1, 1], chOff: [0, 0], chExt: [1, 1] }, [0, 0], p).map(x => ({ ...x, pageRect: null })) } : {}) };
    const off = [origin[0] + (m.childRect.off[0] - tf.chOff[0]) * sx, origin[1] + (m.childRect.off[1] - tf.chOff[1]) * sy];
    const ext = [m.childRect.ext[0] * sx, m.childRect.ext[1] * sy];
    const row = { ...base, pageRect: { off, ext } };
    if (m.kind === 'group') {
      row.transform = m.transform || null;
      row.members = validTransform(m.transform) ? composed(m.members, { off, ext, chOff: m.transform.chOff, chExt: m.transform.chExt }, off, p) : composed(m.members, { off: [0, 0], ext: [1, 1], chOff: [0, 0], chExt: [1, 1] }, [0, 0], p).map(x => ({ ...x, pageRect: null }));
      if (!validTransform(m.transform)) row.gap = 'UNOBSERVABLE:group-transform-unreadable';
    }
    return row;
  });
}
const unframed = (members, path = '') => members.map((m, i) => { const p = path === '' ? String(i) : `${path}.${i}`; return { path: p, kind: m.kind, docPrId: m.docPrId, name: m.name, text: m.text, childRect: m.childRect, pageRect: null, ...(m.kind === 'group' ? { transform: m.transform || null, members: unframed(m.members, p) } : {}) }; });

/** the top-level body elements (w:p / w:tbl / w:sdt directly under w:body) as [start, end, tag] spans: the live document's own element order */
function bodyElements(xml) {
  const b = xml.match(/<w:body\b[^>]*>/); if (!b) return null;
  const re = /<(\/?)(w:p|w:tbl|w:sdt)\b[^>]*?(\/?)>/g; re.lastIndex = b.index + b[0].length;
  const out = []; let depth = 0; let startAt = -1; let startTag = null; let m;
  while ((m = re.exec(xml))) {
    const closing = m[1] === '/'; const selfClosing = m[3] === '/';
    if (!closing) {
      if (depth === 0) { startAt = m.index; startTag = m[2]; if (selfClosing) { out.push([startAt, m.index + m[0].length, startTag]); continue; } }
      if (!selfClosing) depth += 1;
    } else { depth -= 1; if (depth === 0) out.push([startAt, m.index + m[0].length, startTag]); if (depth < 0) return null; }
  }
  return out;
}

function storedGroups(documentXml) {
  if (typeof documentXml !== 'string') return { groups: null, gap: 'UNOBSERVABLE:group-stored-read-unavailable:no-document-xml' };
  const xml = documentXml; const els = bodyElements(xml);
  const groups = [];
  const re = /<w:drawing\b[\s\S]*?<\/w:drawing>/g; let dm;
  while ((dm = re.exec(xml))) {
    const drawing = dm[0];
    const gs = drawing.indexOf('<wpg:wgp');
    if (gs < 0) continue;
    const ge = elementEnd(drawing, gs, 'wpg:wgp');
    const docPr = drawing.match(/<wp:docPr\b([^>]*?)\/?>/); const dp = docPr ? attrsOf(docPr[1]) : {};
    const wpExt = (() => { const e = drawing.match(/<wp:extent\b([^>]*?)\/?>/); if (!e) return null; const a = attrsOf(e[1]); return numOrNull(a.cx) === null || numOrNull(a.cy) === null ? null : { cx: numOrNull(a.cx), cy: numOrNull(a.cy) }; })();
    const el = els ? els.findIndex(([s, e]) => dm.index >= s && dm.index < e) : -1;
    const base = { index: groups.length, container: el < 0 ? null : (els[el][2] === 'w:p' ? 'paragraph' : (els[el][2] === 'w:tbl' ? 'table' : 'sdt')), bodyIndex: el < 0 ? null : el, paragraph: el >= 0 && els[el][2] === 'w:p' ? textOfPara(xml.slice(els[el][0], els[el][1]).replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/g, '')) : null,
      anchorKind: /<wp:anchor\b/.test(drawing) ? 'anchor' : (/<wp:inline\b/.test(drawing) ? 'inline' : null), docPrId: numOrNull(dp.id), name: dp.name === undefined ? null : decode(dp.name), ext: wpExt };
    if (ge < 0) { groups.push({ ...base, transform: null, members: [], gap: 'UNOBSERVABLE:group-structure-unparseable' }); continue; }
    const g = parseGroup(drawing.slice(gs, ge));
    if (g.unparseable) { groups.push({ ...base, transform: g.transform, members: unframed(g.members), gap: 'UNOBSERVABLE:group-structure-unparseable' }); continue; }
    if (!validTransform(g.transform)) { groups.push({ ...base, transform: g.transform, members: unframed(g.members), gap: 'UNOBSERVABLE:group-transform-unreadable' }); continue; }
    groups.push({ ...base, transform: g.transform, members: composed(g.members, g.transform, g.transform.off, '') });
  }
  return { groups };
}

/** read_images' groupShapeImages rows + groupIndex / groupPath (or a named groupPathGap) */
function attachGroupPaths(rows, stored) {
  if (!Array.isArray(rows)) return rows;
  return rows.map(row => {
    const fail = reason => ({ ...row, groupIndex: null, groupPath: null, groupPathGap: `UNOBSERVABLE:group-path-${reason}` });
    if (!stored || !Array.isArray(stored.groups)) return fail('stored-groups-unavailable');
    if (row.part !== 'body' || !Number.isInteger(row.paragraphIndex)) return fail('not-a-top-level-body-paragraph');
    if (!Number.isInteger(row.groupChildIndex)) return fail('no-group-child-index');
    const cand = stored.groups.filter(g => g.container === 'paragraph' && g.bodyIndex === row.paragraphIndex);
    if (cand.length === 0) return fail('no-stored-group-at-that-paragraph');
    if (cand.length > 1) return fail('several-stored-groups-in-that-paragraph');
    const g = cand[0];
    if (typeof row.paragraph === 'string' && typeof g.paragraph === 'string' && row.paragraph !== g.paragraph) return fail('paragraph-text-differs');
    const mem = g.members[row.groupChildIndex];
    if (!mem || mem.kind !== 'image') return fail('stored-member-at-that-position-is-not-an-image');
    return { ...row, groupIndex: g.index, groupPath: String(row.groupChildIndex), groupPathGap: null };
  });
}

module.exports = { storedGroups, attachGroupPaths, parseGroup, bodyElements, elementEnd, xfrmOf };
