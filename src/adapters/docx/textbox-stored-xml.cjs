'use strict';

/**
 * GH #441 U2: a pure, package-level read of the TEXT BOX layout of every DrawingML shape (wps:wsp) in word/document.xml -- the inner margins
 * (wps:bodyPr lIns / tIns / rIns / bIns, EMU), the vertical alignment (bodyPr anchor t / ctr / b) and EVERY paragraph of the box (wps:txbx > w:txbxContent).
 * The live read (docx-shapes-read.cjs) returns only the FIRST paragraph and none of the layout, and the engine's own ToJSON read is not trusted for
 * these values (it returned a different align than the stored one for an image in GH #440), so the STORED package is the measure.
 *
 * The live shape list and the stored drawing list are joined BY POSITION and the join is RECONCILED, never assumed: equal counts, and per position the
 * same first-paragraph text and the same extent. Anything else leaves every row's `textbox` as ONE named gap -- never a guess, never a partial join.
 * Pure (no I/O): the package fetch happens in the server layer.
 *
 * GH #442 U2: each text box also carries `bodyPr` -- the STORED overflow-like attributes (vertOverflow, horzOverflow, wrap) and the autofit child (noAutofit | spAutoFit | normAutofit with
 * fontScale / lnSpcReduction), read ONLY from inside the shape's own wps:bodyPr, each null when not stored (never a default guess) -- and a constant `overflow`: the GH #442 U1 LIVE probe
 * measured that the engine has NO overflow / clipping signal (13 read-only getters, none separates an overflowing box from fitting ones; ToJSON bodyPr overflow keys null), so the
 * overflow state is a NAMED not-observable, and the rendered check is #460.
 *
 * GH #443 U2: every shape (a LINE too) also carries `line` { dash, flipH, flipV } from the STORED package -- the a:prstDash val inside the shape's own a:ln (a:custDash -> 'custDash'), and the
 * flip attributes of the shape's own wps:spPr a:xfrm (1 | true -> true, 0 | false -> false); each null when not stored (never a default guess). attachTextBoxes returns them as `lines`, on the SAME
 * reconciled join. A shape with NO text box (a line) is reconciled by count + extent alone -- its live text may be a named gap (a line has no text content to read).
 *
 * GH #446 U2 kor2: a drawing GROUP's member shapes are not boxes of this list (they are not in the live shape list either) -- see storedTextBoxes.
 *
 * GH #444 U2: a LINE / straight-connector shape's `lines` entry also carries `endpoints` (begin / end in EMU + the frame, or a NAMED gap), `rotation` (degrees, null when not stored) and `connection`
 * (the stored a:stCxn / a:endCxn resolved to the target shape's index + text -- connector-stored.cjs), from the SAME stored read; every other shape's entry is unchanged.
 */

const { isLinePreset, endpointsOf, connectionOf } = require('./connector-stored.cjs'); // GH #444 U2
const ANCHOR_NAMES = Object.freeze({ t: 'top', ctr: 'center', b: 'bottom' });
const EXTENT_TOLERANCE_EMU = 1;
/** storedTextboxAutofitByAnchor's sentinel for "this slot resolves, but its wps:wsp has no
 * wps:txbx -- CONFIRMED not a text box", distinct from `undefined` (the chain itself does not
 * resolve: unknown/ambiguous anchor, broken chain). A genuine text box's own stored value can
 * legitimately be `null` (no autofit child yet, e.g. freshly created -- LIVE-verified, card
 * since a genuine box can legitimately store no autofit yet), so `null` cannot double as this sentinel. */
const NOT_A_TEXTBOX = 'NOT_A_TEXTBOX';
const OVERFLOW_UNOBSERVABLE_REASON = 'no-engine-signal-render-required';

const { decodeXmlEntitiesAndCharRefs: decode } = require('../../shared/xml-entities.cjs');
const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();

/** every top-level `<w:drawing>...</w:drawing>` span; null when drawings are NESTED (a drawing inside a text box) -- the join cannot be trusted then */
function drawingSpans(xml) {
  const re = /<w:drawing\b|<\/w:drawing>/g; const spans = []; let depth = 0; let start = -1; let m;
  while ((m = re.exec(xml)) !== null) {
    if (m[0] === '</w:drawing>') { depth -= 1; if (depth < 0) return null; if (depth === 0) spans.push(xml.slice(start, m.index + m[0].length)); } else { if (depth === 0) start = m.index; depth += 1; if (depth > 1) return null; }
  }
  return depth === 0 ? spans : null;
}

function paragraphsOf(txbxXml) {
  const out = [];
  for (const p of txbxXml.match(/<w:p\b(?:[^>]*\/>|[\s\S]*?<\/w:p>)/g) || []) {
    let text = '';
    for (const m of p.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br\b[^>]*\/>/g)) text += m[1] !== undefined ? decode(m[1]) : (m[0].startsWith('<w:tab') ? '\t' : '\n');
    out.push(text);
  }
  return out;
}

/** GH #442 U2: the stored overflow-like part of ONE shape's wps:bodyPr; every field null when not stored. Autofit is read only from inside the bodyPr span. */
function bodyPrOf(drawingXml) {
  const out = { vertOverflow: null, horzOverflow: null, wrap: null, autofit: null };
  const open = drawingXml.match(/<wps:bodyPr\b([^>]*?)(\/?)>/);
  if (!open) return out;
  const attr = (src, name) => { const m = src.match(new RegExp(`\\b${name}="([^"]*)"`)); return m ? decode(m[1]) : null; };
  const int = v => (v !== null && /^-?\d+$/.test(v) ? Number(v) : null);
  out.vertOverflow = attr(open[1], 'vertOverflow'); out.horzOverflow = attr(open[1], 'horzOverflow'); out.wrap = attr(open[1], 'wrap');
  if (open[2] === '/') return out;
  const rest = drawingXml.slice(drawingXml.indexOf(open[0]) + open[0].length);
  const close = rest.indexOf('</wps:bodyPr>');
  const inner = close < 0 ? '' : rest.slice(0, close);
  const fit = inner.match(/<a:(noAutofit|spAutoFit|normAutofit)\b([^>]*?)\/?>/);
  if (fit) out.autofit = fit[1] === 'normAutofit' ? { type: 'normAutofit', fontScale: int(attr(fit[2], 'fontScale')), lnSpcReduction: int(attr(fit[2], 'lnSpcReduction')) } : { type: fit[1] };
  return out;
}

/**
 * GH #441 U-AF2: every wps:wsp text-box drawing reachable by `{ afterParagraph, ordinal }` -- the
 * EXACT SAME chain-walk shape-edit.cjs's own LIVE `findDrawingParaIndex` (drawing-resolve.cjs's
 * `chainFinderSource`) uses, re-derived here on RAW `document.xml` (no live document): the anchor
 * paragraph's text must be UNIQUE in the body (never guessed when ambiguous), then `ordinal`
 * (1-based) counts the CONSECUTIVE empty-text paragraphs immediately after it, each carrying
 * EXACTLY ONE wps:wsp drawing -- a chain that breaks (wrong text, no drawing, more than one
 * drawing) stops there, the SAME "drawing-chain-broken" semantics the live walk uses. Keyed by
 * `"<anchorText>\u0000<ordinal>"` so a caller's `selector` maps onto it directly. Each value is
 * `bodyPrOf(...).autofit` (null when not stored). Paragraph-sequential, the SAME simplification
 * line-ends-xml.cjs's own storedLineRowsByAnchor() already makes (no table/sectPr interleaving).
 * Pure (no I/O).
 *
 * FIXED (a LIVE acceptance run against the real product): a text box's OWN internal content (wps:txbx >
 * w:txbxContent > w:p > w:r > w:t, OR the mc:Fallback's legacy v:textbox > w:txbxContent > w:p
 * for a shape Word/DS wraps in mc:AlternateContent for compatibility) is a NESTED `<w:p>`/`<w:t>`
 * inside the drawing -- the naive non-greedy `<w:p>...<\/w:p>` split stopped at that NESTED
 * closing tag (never the OUTER paragraph's own), and even where it didn't, the outer paragraph's
 * text scan picked up the box's OWN text, making a slot with real content LOOK non-empty -- so
 * EVERY text-bearing box broke the chain (a box created with no text, like the family's own
 * NOT_TEXTBOX fixture, has no nested w:t and happened to survive). Every top-level
 * `<mc:AlternateContent>...</mc:AlternateContent>` span is swallowed FIRST (so a bare
 * `<w:drawing>` inside its mc:Choice is never separately re-swallowed), then every remaining
 * top-level `<w:drawing>...</w:drawing>` span -- each becomes an opaque placeholder token BEFORE
 * the paragraph split (the SAME depth-aware walk drawingSpans() already uses for one tag family,
 * generalised here to two, so a drawing nested inside another -- a group's member shape -- is
 * correctly swallowed into its own outer span, never double-counted). The paragraph split and
 * its text scan then see ONLY the outer document's own structure, and each placeholder resolves
 * back to the real span text for the wps:wsp test and bodyPrOf() (both substring-search, so
 * passing the WIDER mc:AlternateContent span -- Choice AND Fallback together -- is harmless:
 * the Fallback's v:... elements never match wps:wsp or wps:bodyPr).
 */
/** depth-aware: every top-level `<${tag}...>...</${tag}>` span becomes a `\u0000<marker><n>\u0000`
 * token recorded in `spans` (shared across calls, so callers can swallow several tag families into
 * ONE token space); a tag nested inside an already-open same-named tag is swallowed into its own
 * outer span, never double-counted (the SAME algorithm drawingSpans() uses, generalised to any tag). */
function swallowSpans(xml, tag, marker, spans) {
  const re = new RegExp(`<${tag}\\b|<\\/${tag}>`, 'g');
  let depth = 0; let start = -1; let m; const parts = []; let cursor = 0;
  while ((m = re.exec(xml)) !== null) {
    if (m[0] === `</${tag}>`) {
      depth -= 1;
      if (depth === 0) {
        const span = xml.slice(start, m.index + m[0].length);
        const token = `\u0000${marker}${spans.length}\u0000`;
        spans.push(span);
        parts.push(xml.slice(cursor, start), token);
        cursor = m.index + m[0].length;
      }
    } else { if (depth === 0) start = m.index; depth += 1; }
  }
  parts.push(xml.slice(cursor));
  return parts.join('');
}
function storedTextboxAutofitByAnchor(documentXml) {
  const spans = [];
  let flattened = String(documentXml || '');
  flattened = swallowSpans(flattened, 'mc:AlternateContent', 'SPAN', spans);
  flattened = swallowSpans(flattened, 'w:drawing', 'SPAN', spans);
  const paras = flattened.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) || [];
  const rows = paras.map(p => {
    const text = (p.match(/<w:t\b[^>]*>([^<]*)<\/w:t>/g) || []).map(t => t.replace(/<\/?w:t[^>]*>/g, '')).join('');
    const wsp = (p.match(/\u0000SPAN(\d+)\u0000/g) || [])
      .map(tok => spans[Number(tok.replace(/\u0000/g, '').slice('SPAN'.length))])
      .filter(d => /<wps:wsp\b/.test(d));
    return { text: decode(text), wsp };
  });
  const out = {};
  for (let i = 0; i < rows.length; i += 1) {
    const anchorText = rows[i].text;
    if (!anchorText) continue;
    if (rows.filter(r => r.text === anchorText).length > 1) continue; // ambiguous anchor -- never guessed
    let idx = i;
    for (let ordinal = 1; ; ordinal += 1) {
      idx += 1;
      const slot = rows[idx];
      if (!slot || slot.text !== '' || slot.wsp.length !== 1) break;
      // FIXED (a /17 LIVE round's own finding): a wps:wsp with NO wps:txbx child (a
      // plain, non-text-box shape) still carries its own <wps:bodyPr>, and that bodyPr's default
      // autofit is noAutofit -- the SAME value a genuine none-request's wantType resolves to, so
      // the pre-dispatch SATISFIED hold (resolveStoredTextboxAutofitSteps, docx-write-tools.cjs)
      // was coincidentally matching on a shape that is not a text box at all, short-circuiting
      // the LIVE Bridge handler's OWN named "not-a-textbox" refusal. The chain-walk's OWN
      // continuation (the loop condition above) is UNCHANGED -- it must keep counting ordinals
      // exactly like the LIVE walk does, txbx or not.
      //
      // SECOND FIX (a LATER /17 LIVE round): `continue` here (never recording a key) left the
      // slot indistinguishable from a chain that does not resolve at ALL -- the caller saw
      // `undefined` either way and fell through to the live Bridge call, which WROTE (every
      // wps:wsp shape has setTextFitType/getTextFitType; the Bridge's own not-a-textbox check
      // never actually fires) and only failed AFTER the fact, on the post-save stored-verify.
      // The slot NOW gets the NOT_A_TEXTBOX sentinel instead, so a caller can refuse BEFORE
      // dispatch -- never writing at all -- while an UNRESOLVED chain still gets plain
      // `undefined` (never a guess, falls through exactly as before).
      if (!/<wps:txbx\b/.test(slot.wsp[0])) { out[`${anchorText}\u0000${ordinal}`] = NOT_A_TEXTBOX; continue; }
      out[`${anchorText}\u0000${ordinal}`] = bodyPrOf(slot.wsp[0]).autofit;
    }
  }
  return out;
}

/** GH #443 U2: the stored dash + flips of ONE shape drawing; every field null when not stored. */
function lineOf(drawingXml) {
  const spPr = (drawingXml.match(/<wps:spPr\b[\s\S]*?<\/wps:spPr>/) || [''])[0];
  const flip = name => { const m = spPr.match(new RegExp(`<a:xfrm\\b[^>]*?\\b${name}="([^"]*)"`)); if (!m) return null; return m[1] === '1' || m[1] === 'true' ? true : (m[1] === '0' || m[1] === 'false' ? false : null); };
  const ln = spPr.match(/<a:ln\b[^>]*?(?:\/>|>([\s\S]*?)<\/a:ln>)/);
  const inner = ln && ln[1] ? ln[1] : '';
  const dashM = inner.match(/<a:prstDash\b[^>]*?\bval="([^"]*)"/);
  return { dash: dashM ? decode(dashM[1]) : (/<a:custDash\b/.test(inner) ? 'custDash' : null), flipH: flip('flipH'), flipV: flip('flipV') };
}

/** GH #444 U2: the stored geometry + identity + connection props of ONE shape drawing (a parser of the drawing span only); every field null when not stored. */
function geometryOf(d) {
  const attrs = s => { const o = {}; for (const m of String(s || '').matchAll(/([A-Za-z:]+)="([^"]*)"/g)) o[m[1]] = m[2]; return o; };
  const num = v => (v === undefined || v === null || v === '' || !/^-?\d+$/.test(String(v)) ? null : Number(v));
  const wsp = (d.match(/<wps:wsp\b[\s\S]*<\/wps:wsp>/) || [''])[0];
  const dp = attrs((d.match(/<wp:docPr\b([^>]*?)\/?>/) || [null, ''])[1]);
  const cnvPr = wsp.match(/<wps:cNvPr\b([^>]*?)\/?>/);
  const cnv = wsp.match(/<wps:cNvCnPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/wps:cNvCnPr>)/); const cnvInner = cnv ? (cnv[1] || '') : '';
  const cx = tag => { const m = cnvInner.match(new RegExp(`<a:${tag}\\b([^>]*?)\\/?>`)); if (!m) return null; const a = attrs(m[1]); return { id: num(a.id), idx: num(a.idx) }; };
  const xf = wsp.match(/<a:xfrm\b([^>]*)>([\s\S]*?)<\/a:xfrm>/); const xa = attrs(xf ? xf[1] : ''); const off = attrs((xf && xf[2].match(/<a:off\b([^>]*?)\/?>/) || [null, ''])[1]); const ext = attrs((xf && xf[2].match(/<a:ext\b([^>]*?)\/?>/) || [null, ''])[1]);
  const flip = v => (v === undefined ? null : (v === '1' || v === 'true' ? true : (v === '0' || v === 'false' ? false : null)));
  const pos = axis => { const m = d.match(new RegExp(`<wp:position${axis}\\b([^>]*)>([\\s\\S]*?)<\\/wp:position${axis}>`)); if (!m) return null; const a = attrs(m[1]); const al = (m[2].match(/<wp:align>([^<]*)<\/wp:align>/) || [])[1]; const po = (m[2].match(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/) || [])[1]; return { relativeFrom: a.relativeFrom || null, align: al === undefined ? null : al, posOffset: po === undefined ? null : Number(po) }; };
  return {
    prst: (d.match(/<a:prstGeom\b[^>]*\bprst="([^"]*)"/) || [])[1] || null,
    ids: { docPrId: num(dp.id), cNvPrId: cnvPr ? num(attrs(cnvPr[1]).id) : null },
    cxn: { st: cx('stCxn'), end: cx('endCxn') },
    geom: { anchorKind: /<wp:anchor\b/.test(d) ? 'anchor' : (/<wp:inline\b/.test(d) ? 'inline' : null), posH: pos('H'), posV: pos('V'), off: { x: num(off.x), y: num(off.y) }, ext: { cx: num(ext.cx), cy: num(ext.cy) }, flipH: flip(xa.flipH), flipV: flip(xa.flipV), rot: num(xa.rot) },
  };
}

/** word/document.xml -> { nested: true } | { boxes: [{ cx, cy, hasTextBox, paragraphs, insetsEmu, verticalAlign } ...] } -- one entry per wps:wsp drawing, document order */
function storedTextBoxes(documentXml) {
  const spans = drawingSpans(String(documentXml || ''));
  if (spans === null) return { nested: true, boxes: [] };
  const num = v => (v === null || v === undefined ? null : Number(v));
  const boxes = [];
  for (const d of spans) {
    if (!/<wps:wsp\b/.test(d)) continue;
    // GH #446 U2 kor2: a drawing GROUP (wpg:wgp) is NOT in the live shape list (doc.GetAllShapes() lists neither the group nor its members -- GH #446 U1 LIVE), but its member wps:wsp are textually inside the span: counting
    // them made the join `shape-count-differs:live=1:stored=2` on every document that has a group and an ungrouped shape (textbox / line props of the OUTSIDE shape became ONE named gap). The group hierarchy is read by group-stored-xml.cjs.
    if (/<wpg:wgp\b/.test(d)) continue;
    const ext = d.match(/<wp:extent\b[^>]*?cx="(\d+)"[^>]*?cy="(\d+)"/);
    const txbx = d.match(/<w:txbxContent\b[^>]*>([\s\S]*?)<\/w:txbxContent>/);
    const body = d.match(/<wps:bodyPr\b([^>]*?)\/?>/);
    const at = name => { if (!body) return null; const m = body[1].match(new RegExp(`\\b${name}="(-?\\d+)"`)); return m ? num(m[1]) : null; };
    const anchorM = body ? body[1].match(/\banchor="([^"]*)"/) : null;
    boxes.push({
      cx: ext ? Number(ext[1]) : null, cy: ext ? Number(ext[2]) : null, hasTextBox: !!txbx,
      paragraphs: txbx ? paragraphsOf(txbx[1]) : null,
      insetsEmu: { left: at('lIns'), top: at('tIns'), right: at('rIns'), bottom: at('bIns') },
      verticalAlign: anchorM ? (ANCHOR_NAMES[anchorM[1]] || `UNMAPPED:${anchorM[1]}`) : null,
      bodyPr: bodyPrOf(d),
      line: lineOf(d),
      ...geometryOf(d),
    });
  }
  return { nested: false, boxes };
}

/**
 * liveRows (document.shapes rows: text, widthEmu, heightEmu) + the stored boxes -> { textboxes: [textbox | null ...] , reconciled, reason }.
 * A row with no w:txbxContent gets `null` (not a text box). On ANY disagreement `textboxes` is null and `reason` names it.
 */
function attachTextBoxes(liveRows, stored) {
  if (!Array.isArray(liveRows)) return { textboxes: null, lines: null, reconciled: false, reason: 'live-shapes-unreadable' };
  if (!stored || stored.nested) return { textboxes: null, lines: null, reconciled: false, reason: 'nested-drawings-in-stored-document' };
  const boxes = stored.boxes;
  if (boxes.length !== liveRows.length) return { textboxes: null, lines: null, reconciled: false, reason: `shape-count-differs:live=${liveRows.length}:stored=${boxes.length}` };
  const out = []; const rowGaps = {};
  // GH #444 U2: a line / straight-connector row also gets endpoints / rotation / connection (the connection resolves against ALL stored shapes, so it is computed from the whole list)
  const lineExtras = i => {
    const b = boxes[i]; if (!isLinePreset(b.prst)) return {};
    const e = endpointsOf(b.geom); const c = connectionOf(boxes, i);
    return { endpoints: e.gap ? `UNOBSERVABLE:endpoints-${e.gap}` : e.endpoints, rotation: typeof b.geom.rot === 'number' ? b.geom.rot / 60000 : null, connection: c };
  };
  for (let i = 0; i < boxes.length; i += 1) {
    const live = liveRows[i]; const box = boxes[i];
    const liveW = Number(live.widthEmu); const liveH = Number(live.heightEmu);
    if (!Number.isFinite(liveW) || !Number.isFinite(liveH) || box.cx === null || box.cy === null || Math.abs(liveW - box.cx) > EXTENT_TOLERANCE_EMU || Math.abs(liveH - box.cy) > EXTENT_TOLERANCE_EMU) {
      // a TEXT BOX with a different extent breaks the join as before (never a partial join of text). GH #443 U2 round 3: a shape with NO text box (a line) whose live extent differs -- a sub-millimetre
      // line is read back with a different (rounded) extent -- gaps THAT ROW's line props only (named), it does not take every other row down with it; the count, the other rows' extents and the
      // text check still guard the order
      if (box.hasTextBox) return { textboxes: null, lines: null, reconciled: false, reason: `extent-differs-at-position-${i}` };
      rowGaps[i] = `UNOBSERVABLE:line-stored-row-extent-differs:live=${liveW}x${liveH}:stored=${box.cx}x${box.cy}`;
    }
    const firstStored = box.hasTextBox && box.paragraphs.length ? box.paragraphs[0] : '';
    // GH #443 U2: a shape with NO text box (a line) has no text content to read -- a NAMED-GAP live text does not break its join (count + extent already matched); a text box still needs its text
    const gapText = typeof live.text === 'string' && live.text.indexOf('UNOBSERVABLE:') === 0;
    if (!(gapText && !box.hasTextBox) && (typeof live.text !== 'string' || gapText || norm(live.text) !== norm(firstStored))) {
      return { textboxes: null, lines: null, reconciled: false, reason: `first-paragraph-differs-at-position-${i}` };
    }
    out.push(box.hasTextBox ? { insetsEmu: { ...box.insetsEmu }, verticalAlign: box.verticalAlign, paragraphs: box.paragraphs.slice(),
      bodyPr: { ...box.bodyPr, autofit: box.bodyPr.autofit ? { ...box.bodyPr.autofit } : null }, overflow: { observable: false, reason: OVERFLOW_UNOBSERVABLE_REASON } } : null);
  }
  return { textboxes: out, lines: boxes.map((b, i) => (rowGaps[i] !== undefined ? rowGaps[i] : { ...b.line, ...lineExtras(i) })), reconciled: true, reason: null };
}

// GH #441 U-AF2: the PRODUCT schema's own autofit names -> the OOXML a:* child tag names bodyPrOf() parses.
const AUTOFIT_OOXML_OF = Object.freeze({ none: 'noAutofit', shrinkText: 'normAutofit', resizeShape: 'spAutoFit' });

/**
 * VERIFIED | MISMATCH | NOT_MEASURED. `op` = { afterParagraph, ordinal, autofit } (the PRODUCT
 * schema's own name). `before` / `after` = storedTextboxAutofitByAnchor() of the SAME document,
 * read before / after the write. VERIFIED needs: the target key resolves after the write; its
 * stored autofit TYPE equals AUTOFIT_OOXML_OF[op.autofit] (fontScale/lnSpcReduction, if any, are
 * NEVER judged -- the engine computes them, the readback only RECORDS them); every OTHER
 * anchor/ordinal key is byte-identical to before. Anything else is a named MISMATCH, never a
 * guessed success. NOT_MEASURED when either reader's own result is not a usable object.
 */
function storedTextboxAutofitVerify(op, before, after) {
  if (!before || typeof before !== 'object' || !after || typeof after !== 'object') return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-rows-unreadable', stored: null };
  const key = `${op.afterParagraph}\u0000${op.ordinal}`;
  const a = after[key];
  if (a === undefined) return { status: 'MISMATCH', mismatches: [{ part: 'target-row', want: `a text box after "${op.afterParagraph}" at ordinal ${op.ordinal}`, have: 'none' }], failureReason: null, stored: null };
  const mismatches = [];
  const wantType = AUTOFIT_OOXML_OF[op.autofit];
  if (!a || a.type !== wantType) mismatches.push({ part: 'autofit', want: wantType, have: a ? a.type : null });
  for (const k of Object.keys(after)) {
    if (k === key) continue;
    if (JSON.stringify(after[k]) !== JSON.stringify((before || {})[k])) mismatches.push({ part: `other-row:${k}`, want: 'unchanged', have: 'changed' });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: a ? { autofit: a } : null };
}

module.exports = { storedTextBoxes, attachTextBoxes, drawingSpans, paragraphsOf, bodyPrOf, lineOf, storedTextboxAutofitByAnchor, storedTextboxAutofitVerify, swallowSpans, AUTOFIT_OOXML_OF, ANCHOR_NAMES, EXTENT_TOLERANCE_EMU, OVERFLOW_UNOBSERVABLE_REASON, NOT_A_TEXTBOX };
