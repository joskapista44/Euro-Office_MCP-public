'use strict';

/**
 * GH #309 (insert_shape): the PAGE-SIDE shape read of the DOCX driver's readLive. `readShapesInto` is injected into the callCommand body as its own SOURCE (`SHAPES_READ_CALL`),
 * so it MUST stay self-contained: no outer variable, no require, no regex literal with a backslash, no backtick / dollar-brace (the body is a template literal) -- the SAME contract
 * docx-images-read.cjs states for IMAGES_READ_CALL.
 *
 * LIVE-measured (test/live/docx-gh309-shape-read-probe.live.cjs, fresh reopen of the stored document): doc.GetAllShapes() lists a DrawingML shape (class 'shape') and NOT an image;
 * GetAllImages() does NOT list a shape; a shape's own text is GetDocContent().GetElement(0).GetText(); GetWidth() / GetHeight() read back the requested EMU exactly; the shape's parent
 * paragraph carries NO text of its own, so a paragraph-level GetAllDrawingObjects() on the body element is the link from a shape to its place in the body.
 *
 * WHY A DOCUMENT-LEVEL ROW LIST (like `images`) AND NOT A FIELD ON THE PARAGRAPH BLOCK: the per-paragraph read in docx-driver.cjs skips every paragraph without text
 * (`if (!text.trim()) continue`), and a shape paragraph is exactly such a paragraph -- a per-paragraph field would need that skip rule changed, and with it every consumer's
 * paragraph indexing. A separate list cannot move any other intent's preservation (canonicalBlock never reads it).
 *
 * Each row carries `previous`: the text of the body element IMMEDIATELY BEFORE the shape's own body paragraph (null when that element is not a paragraph, or the shape paragraph is
 * first) -- the anchor relation insert_shape's retry identity is built on. The anchor is found by TEXT, never by wrapper identity (a body element wrapper is new per call).
 * A failed read is 'UNOBSERVABLE:<reason>', never a guessed value. Rows are primitives only.
 *
 * PLACEMENT (GH #309 part 3, LIVE-measured: test/live/docx-gh309-floating-probe.live.cjs): GetWrappingStyle() does NOT exist on this DS; the PROJECTION of ApiDrawing.ToJSON(false, false) -- the
 * same call docx-images-read.cjs projects -- carries drawingType ('inline' | 'anchor'), wrapType, behindDoc and positionH / positionV (relativeFrom + align or posOffset in EMU), and matched the
 * stored wp:anchor / wp:inline, wrap element, behindDoc and position for every measured variant. An INLINE shape reads wrapType 'through' and default positions: only drawingType tells it apart.
 *
 * GH #379 U2b: `preset` / `fill` / `stroke` -- LIVE-measured (test/live/docx-gh379-shapes-charts-read-probe.live.cjs, r1 PASS): ApiShape.GetGeometry().GetPreset() reads back the written
 * preset, in-session and after a fresh reopen; ApiShape.GetFill() / GetLine() are PUBLIC and, before this unit, never called by this reader. `fill` discriminates on the ACTUAL,
 * LIVE-measured ApiFill.ToJSON() shape -- a first, CODE-READ-ONLY guess (bare {type:'solid',color} / {gsLst:[...]}) was WRONG and caught by r1: the real result is a top-level envelope
 * {type:'fill', fill:{...}, transparent}, and the REAL discriminator is the INNER fill.type ('solid' | a gradient; a bare, unwrapped object is still accepted, for a shape this file has
 * not yet measured). A colour can ALSO be double-wrapped (a 'uniColor' envelope: {rgba, color:{rgba, type:'srgb'}, type:'uniColor'}) -- colorOf unwraps `.color` until an `rgba` leaf is
 * found. A blip / pattern fill (neither ever written by shape-insert.cjs) is a NAMED `UNOBSERVABLE:fill-type-unrecognized`, never guessed. `color` is `{type:'srgb', color:<RRGGBB hex>}`
 * plus an `alpha` field ONLY when it is not 255 (shape-insert.cjs never sets one, so this branch is LIVE-measured absent in practice, not exercised). `stroke` is `{widthEmu, color}` --
 * the SAME color shape as fill.color; a non-solid line fill (never written) degrades `color` to a NAMED gap, not a guess.
 */
function readShapesInto(doc, docInfo) {
  // GH #439 U3: the engine's ToJSON reads a STORED vertical align top of a shape as outside (LIVE, GH #440 round 9: all three reference frames; center / bottom read correctly) -- the same engine alias
  // the image read maps back. ONE named function, the VERTICAL axis only (the horizontal alias was not measured); every other value passes through. A genuinely stored outside (Word-authored; the
  // setters never write it) reads as top too -- a named limit. Used by the row below, so the read AND set_shape_position's verify see the SAME value. (No backtick / dollar-brace in this source.)
  const liveVerticalAlignToStored = align => (align === 'outside' ? 'top' : align);
  const unobservable = e => 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80);
  const num = v => (typeof v === 'number' && isFinite(v) ? v : null);
  const textOf = p => { const t = String(p.GetText({ Numbering: false })); let n = t.length; while (n > 0 && (t.charCodeAt(n - 1) === 10 || t.charCodeAt(n - 1) === 13)) n -= 1; return t.slice(0, n); };
  const hex2 = v => { const s = Number(v).toString(16).toUpperCase(); return s.length < 2 ? '0' + s : s; };
  // GH #379 r1 LIVE review: a colour can be wrapped in a 'uniColor' envelope ({rgba, color:{rgba,
  // type:'srgb'}, type:'uniColor'}), carrying both a flattened rgba AND a nested one -- unwrap the
  // 'color' field (bounded, never an infinite loop on a malformed/cyclic shape) until an rgba leaf is found.
  const colorOf = c => {
    let node = c;
    let depth = 0;
    while (node && !node.rgba && node.color && depth < 5) { node = node.color; depth += 1; }
    if (node && node.rgba) {
      const out = { type: 'srgb', color: hex2(node.rgba.red) + hex2(node.rgba.green) + hex2(node.rgba.blue) };
      if (typeof node.rgba.alpha === 'number' && node.rgba.alpha !== 255) out.alpha = node.rgba.alpha;
      return out;
    }
    return c ? { type: c.type || 'unknown' } : null;
  };
  const fillOf = apiFill => {
    if (!apiFill) return { type: 'no-fill' };
    let raw;
    try { raw = JSON.parse(apiFill.ToJSON()); } catch (e) { return unobservable(e); }
    // GH #379 r1 LIVE review: the REAL ToJSON wraps the fill under a top-level {type:'fill', fill:{...}}
    // envelope -- the discriminator is the INNER fill.type, not the outer wrapper; a bare (unwrapped)
    // object is still accepted, in case a future caller's ToJSON omits the envelope.
    const j = raw && raw.type === 'fill' && raw.fill && typeof raw.fill === 'object' ? raw.fill : raw;
    // GH #449 U4: the fill top-level transparent field (0..255, 255 opaque; LIVE: the field the opacity write edits) is REPORTED when it is a number -- null / absent stays absent. Whether a STORED alpha reads back through it after a reopen is NEM-MERT
    const tr = raw && typeof raw === 'object' && typeof raw.transparent === 'number' ? { transparent: raw.transparent } : {};
    if (j && j.type === 'solid') return { type: 'solid', color: colorOf(j.color), ...tr };
    if (j && j.type === 'none') return { type: 'none' };
    if (j && j.type === 'noFill') return { type: 'noFill' };
    if (j && Array.isArray(j.gsLst)) return { type: 'gradient', stops: j.gsLst.map(s => ({ pos: s.pos, color: colorOf(s.color) })), ...tr };
    return 'UNOBSERVABLE:fill-type-unrecognized';
  };
  const strokeOf = apiStroke => {
    if (!apiStroke) return { widthEmu: null, color: 'UNOBSERVABLE:no-line' };
    let widthEmu;
    try { widthEmu = num(apiStroke.GetWidth()); } catch (e) { return unobservable(e); }
    let lineFill = null;
    try { lineFill = typeof apiStroke.GetFill === 'function' ? apiStroke.GetFill() : null; } catch { lineFill = null; }
    const f = fillOf(lineFill);
    if (f && typeof f === 'object' && f.type === 'solid') return { widthEmu, color: f.color, ...(typeof f.transparent === 'number' ? { transparent: f.transparent } : {}) };
    return { widthEmu, color: typeof f === 'string' ? f : 'UNOBSERVABLE:stroke-fill-type-' + ((f && f.type) || 'unknown') };
  };
  try {
    if (!doc || typeof doc.GetAllShapes !== 'function') { docInfo.shapes = 'UNOBSERVABLE:no-GetAllShapes'; return; }
    const rows = [];
    const count = doc.GetElementsCount();
    let previous = null;
    let previousIsParagraph = false;
    for (let i = 0; i < count; i += 1) {
      const el = doc.GetElement(i);
      const isParagraph = !!el && typeof el.GetClassType === 'function' && el.GetClassType() === 'paragraph';
      if (isParagraph && typeof el.GetAllDrawingObjects === 'function') {
        let objs = [];
        try { objs = el.GetAllDrawingObjects() || []; } catch { objs = []; }
        for (let k = 0; k < objs.length; k += 1) {
          const d = objs[k];
          let cls = null;
          try { cls = d.GetClassType(); } catch { cls = null; }
          if (cls !== 'shape') continue;
          const row = { index: rows.length, text: null, cx: null, cy: null, paragraph: null, previous: previousIsParagraph ? previous : null,
            drawingType: null, wrapType: null, behindDoc: null, hRel: null, hAlign: null, hOffset: null, vRel: null, vOffset: null,
            preset: null, cornerAdj: null, fill: null, stroke: null, textBody: null,
            lIns: null, tIns: null, rIns: null, bIns: null, bodyAnchor: null, paragraphTexts: null };
          try { row.paragraph = textOf(el); } catch (e) { row.paragraph = unobservable(e); }
          // READ-REWRITES-STORED U7: LIVE (U5 D8a / U6a) GetDocContent() ALONE dirties a document whose shape has NO text body -- it CREATES the body, the editor is then dirty and the DS re-saves the stored package on close.
          // The shape's own ToJSON (NOT dirtying: U6a D9) says whether a body exists: graphic.content === null is the ONLY value that skips the call (textBody 'absent'); a missing key, any object, or an unreadable ToJSON is
          // 'present' / 'unknown' and reads EXACTLY as before (fail-open to the old behaviour -- a wrong guess here can only keep today's defect, never hide a text). An 'absent' shape reads as text '' / paragraphTexts [].
          let textBody = 'unknown';
          try { const j0 = JSON.parse(d.ToJSON(false, false)); const g0 = j0 && typeof j0 === 'object' ? j0.graphic : null; if (g0 && typeof g0 === 'object' && Object.prototype.hasOwnProperty.call(g0, 'content')) textBody = g0.content === null ? 'absent' : 'present'; } catch (e) { textBody = 'unknown'; }
          row.textBody = textBody;
          if (textBody === 'absent') { row.text = ''; row.paragraphTexts = []; } else {
          try { const c = d.GetDocContent(); const first = c ? c.GetElement(0) : null; row.text = first ? textOf(first) : ''; } catch (e) { row.text = unobservable(e); }
          // GH #441 U4: the text of EVERY paragraph of the box (row.text stays the first one) -- a named gap when the content cannot be read
          // GH #441 U6: a NON-PARAGRAPH element (a table) inside the box has no paragraph text -- null at its index, never a throw that makes the whole list unreadable
          try { const c2 = d.GetDocContent(); const n2 = c2.GetElementsCount(); const texts = []; for (let q = 0; q < n2; q += 1) { const e2 = c2.GetElement(q); let cls2 = null; try { cls2 = typeof e2.GetClassType === 'function' ? e2.GetClassType() : null; } catch { cls2 = null; } texts.push(cls2 !== null && cls2 !== 'paragraph' ? null : textOf(e2)); } row.paragraphTexts = texts; } catch (e) { row.paragraphTexts = unobservable(e); }
          }
          try { row.cx = num(d.GetWidth()); row.cy = num(d.GetHeight()); } catch (e) { row.cx = unobservable(e); row.cy = row.cx; }
          try { const g = typeof d.GetGeometry === 'function' ? d.GetGeometry() : null; row.preset = g ? g.GetPreset() : 'UNOBSERVABLE:no-geometry'; } catch (e) { row.preset = unobservable(e); }
          // GH #449 U2: the roundRect corner adjustment ('adj' guide, 0..50000; LIVE: a fresh roundRect reads 16667, GH #449 U1c) -- null for every other preset, a named gap when the read throws
          if (row.preset === 'roundRect') { try { const ga = d.GetGeometry().GetAdjValue('adj'); row.cornerAdj = typeof ga === 'number' && Number.isFinite(ga) ? ga : 'UNOBSERVABLE:corner-adj-not-a-number'; } catch (e) { row.cornerAdj = unobservable(e); } }
          try { row.fill = fillOf(typeof d.GetFill === 'function' ? d.GetFill() : null); } catch (e) { row.fill = unobservable(e); }
          try { row.stroke = strokeOf(typeof d.GetLine === 'function' ? d.GetLine() : null); } catch (e) { row.stroke = unobservable(e); }
          try {
            const j = JSON.parse(d.ToJSON(false, false));
            const str = v => (typeof v === 'string' ? v : null);
            const ph = j.positionH || {};
            const pv = j.positionV || {};
            row.drawingType = str(j.drawingType); row.wrapType = str(j.wrapType); row.behindDoc = typeof j.behindDoc === 'boolean' ? j.behindDoc : null;
            row.hRel = str(ph.relativeFrom); row.hAlign = str(ph.align); row.hOffset = num(ph.posOffset);
            row.vRel = str(pv.relativeFrom); row.vAlign = liveVerticalAlignToStored(str(pv.align)); row.vOffset = num(pv.posOffset);
          } catch (e) { const u = unobservable(e); row.drawingType = u; row.wrapType = u; row.behindDoc = u; row.hRel = u; row.hAlign = u; row.hOffset = u; row.vRel = u; row.vAlign = u; row.vOffset = u; }
          // GH #441 U2: the text box inner margins (bodyPr lIns / tIns / rIns / bIns, EMU) and the vertical anchor (bodyPr anchor), from the SAME ToJSON -- measured FAITHFUL to the stored xml
          // (GH #441 U1b LIVE: every value MATCHED the stored bodyPr right after the setters AND after a real reopen). Searched under the bodyPr object when there is one; a key that is
          // absent stays null (= not stored / not readable, never a default). Kept apart from the placement try above so a failure here never costs the placement fields.
          try {
            const j2 = JSON.parse(d.ToJSON(false, false));
            const findObj = (o, name, depth) => { if (!o || typeof o !== 'object' || depth > 8) return null; for (const k of Object.keys(o)) { if (k === name && o[k] && typeof o[k] === 'object') return o[k]; const r = findObj(o[k], name, depth + 1); if (r) return r; } return null; };
            const findVal = (o, name, depth) => { if (!o || typeof o !== 'object' || depth > 8) return null; for (const k of Object.keys(o)) { const v = o[k]; if (k === name && v !== null && typeof v !== 'object') return v; if (v && typeof v === 'object') { const r = findVal(v, name, depth + 1); if (r !== null) return r; } } return null; };
            const root = findObj(j2, 'bodyPr', 0) || j2;
            const inset = name => { const v = findVal(root, name, 0); return num(v); };
            row.lIns = inset('lIns'); row.tIns = inset('tIns'); row.rIns = inset('rIns'); row.bIns = inset('bIns');
            const a = findVal(root, 'anchor', 0); row.bodyAnchor = typeof a === 'string' ? a : null;
          } catch (e) { const u = unobservable(e); row.lIns = u; row.tIns = u; row.rIns = u; row.bIns = u; row.bodyAnchor = u; }
          rows.push(row);
        }
      }
      if (isParagraph) { try { previous = textOf(el); previousIsParagraph = true; } catch { previous = null; previousIsParagraph = false; } } else { previous = null; previousIsParagraph = false; }
    }
    docInfo.shapes = rows;
  } catch (e) { docInfo.shapes = unobservable(e); }
}

const SHAPES_READ_CALL = `(${readShapesInto.toString()})(doc, docInfo);`;

module.exports = { readShapesInto, SHAPES_READ_CALL };
