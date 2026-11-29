'use strict';

/**
 * GH #466 U1-G3: the STORED side of set_chart_position. A native chart is a w:drawing whose graphic data carries a <c:chart>; an INLINE chart is a <wp:inline>, a floating one a <wp:anchor> with its wrap
 * element (wrapSquare ..) and its positionH / positionV (relativeFrom + posOffset | align). The live chart row carries none of these (size / series / title only), so the SAVED package is the proof, judged here on
 * the document-order list of EVERY w:drawing before and after the write: the target chart holds the requested wrap / position, every OTHER drawing and every body text is unchanged by VALUE (the engine
 * re-serialises parts on a real write, so bytes are never compared). Pure, no I/O.
 */

const EXTENT_TOLERANCE_EMU = 1;
const OFFSET_TOLERANCE_EMU = 1;

const attrOf = (s, n) => { const m = new RegExp(`\\b${n}="([^"]*)"`).exec(s || ''); return m ? m[1] : null; };
// GH #505: wrapNone alone does not distinguish 'in front of text' from 'behind text' -- that is the anchor's OWN `behindDoc`
// attribute (OOXML spec; the public SetWrappingStyle('inFront'|'behind') shape-insert.cjs already measured, GH #309, stores
// wrapNone either way). A tag OTHER than None never carries that ambiguity (square / tight / through / topAndBottom are text-wrapped
// kinds; behindDoc on those is not a published semantic here).
const wrapOf = (inner, behindDoc) => {
  const m = /<wp:wrap(Square|Tight|Through|TopAndBottom|None)\b/.exec(inner);
  if (!m) return null;
  const tag = m[1][0].toLowerCase() + m[1].slice(1);
  return tag === 'none' ? (behindDoc === true ? 'behind' : 'inFront') : tag;
};
function posOf(inner, tag) {
  const m = new RegExp(`<wp:${tag}\\b([^>]*)>([\\s\\S]*?)</wp:${tag}>`).exec(inner); if (!m) return null;
  const off = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(m[2]); const al = /<wp:align>([^<]*)<\/wp:align>/.exec(m[2]);
  return { relativeFrom: attrOf(m[1], 'relativeFrom'), ...(off ? { posOffset: Number(off[1]) } : {}), ...(al ? { align: al[1] } : {}) };
}

/** every w:drawing of word/document.xml, document order: { i, kind: 'inline' | 'anchor' | null, chart, group, extent: [cx, cy] | null, wrap, h, v, name } plus `texts` (the body paragraph texts) */
function storedChartDrawings(documentXml) {
  const xml = String(documentXml || '');
  const drawings = [...xml.matchAll(/<w:drawing\b[\s\S]*?<\/w:drawing>/g)].map((m, i) => {
    const d = m[0]; const anchorOpen = /<wp:anchor\b([^>]*)>/.exec(d); const kind = anchorOpen ? 'anchor' : (/<wp:inline\b/.test(d) ? 'inline' : null);
    const behindDoc = anchorOpen ? attrOf(anchorOpen[1], 'behindDoc') === '1' : false;
    const ext = /<wp:extent\b([^>]*)\/?>/.exec(d); const dp = /<wp:docPr\b([^>]*?)\/?>/.exec(d);
    return { i, kind, chart: /<c:chart\b/.test(d), group: /<wpg:wgp\b/.test(d), extent: ext ? [Number(attrOf(ext[1], 'cx')), Number(attrOf(ext[1], 'cy'))] : null,
      wrap: kind === 'anchor' ? wrapOf(d, behindDoc) : null, h: kind === 'anchor' ? posOf(d, 'positionH') : null, v: kind === 'anchor' ? posOf(d, 'positionV') : null, name: dp ? attrOf(dp[1], 'name') : null };
  });
  const texts = [...xml.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)].map(p => [...p[0].matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(x => x[1]).join('')).filter(Boolean);
  return { drawings, texts };
}

const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const nearExtent = (d, e) => !!d.extent && !!e && Math.abs(d.extent[0] - e.widthEmu) <= EXTENT_TOLERANCE_EMU && Math.abs(d.extent[1] - e.heightEmu) <= EXTENT_TOLERANCE_EMU;
const axisHolds = (stored, want) => !!stored && stored.relativeFrom === want.relativeTo && (want.align !== undefined ? stored.align === want.align : (stored.align === undefined && typeof stored.posOffset === 'number' && Math.abs(stored.posOffset - want.offsetEmu) <= OFFSET_TOLERANCE_EMU));

/** what the request promises about the target drawing: kind anchor, the wrap (explicit or implied), each requested axis -- the diffs name what the saved chart does NOT hold */
function holdsRequest(d, req) {
  const diffs = [];
  if (!d) return ['target-chart-not-found'];
  if (d.kind !== 'anchor') diffs.push(`kind ${d.kind} != anchor`);
  if (req.wrap !== undefined && d.wrap !== req.wrap) diffs.push(`wrap ${d.wrap} != ${req.wrap}`);
  if (req.horizontal !== undefined && !axisHolds(d.h, req.horizontal)) diffs.push(`positionH ${JSON.stringify(d.h)} != ${JSON.stringify(req.horizontal)}`);
  if (req.vertical !== undefined && !axisHolds(d.v, req.vertical)) diffs.push(`positionV ${JSON.stringify(d.v)} != ${JSON.stringify(req.vertical)}`);
  return diffs;
}

/**
 * VERIFIED | MISMATCH | NOT_MEASURED. `req` = { wrap?, horizontal?, vertical? } (the EFFECTIVE request: an implied wrap is already in it), `extent` = the target chart's own live { widthEmu, heightEmu } (the handle that survives
 * a save). The drawing count must not move; exactly the target chart may change, every OTHER drawing and every text identical by value; with several extent-twins the CHANGED one is the target, and when nothing changed the
 * unique extent-match that already holds the request is (a re-write of the same values). `stored` = { wrap, horizontal, vertical } of the target as the saved package holds them.
 */
function storedChartPositionVerify(req, extent, before, after) {
  const ok = x => x && Array.isArray(x.drawings) && Array.isArray(x.texts);
  if (!ok(before) || !ok(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-drawings-unreadable', stored: null };
  if (!extent || typeof extent.widthEmu !== 'number' || typeof extent.heightEmu !== 'number') return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'target-extent-unknown', stored: null };
  if (after.drawings.length !== before.drawings.length) return { status: 'MISMATCH', mismatches: [{ part: 'drawing-count', want: before.drawings.length, have: after.drawings.length }], failureReason: null, stored: null };
  const mismatches = []; let wrapSource = null;
  const changed = after.drawings.map((d, i) => i).filter(i => !same(before.drawings[i], after.drawings[i]));
  const charts = after.drawings.filter(d => d.chart && nearExtent(d, extent)).map(d => d.i);
  if (charts.length === 0) return { status: 'MISMATCH', mismatches: [{ part: 'target-chart', want: `a chart of ${extent.widthEmu}x${extent.heightEmu} EMU`, have: 'none' }], failureReason: null, stored: null };
  const holding = charts.filter(i => holdsRequest(after.drawings[i], req).length === 0);
  const target = changed.length ? changed.find(i => charts.includes(i)) : (holding.length === 1 ? holding[0] : undefined);
  if (changed.length > 1) mismatches.push({ part: 'other-drawing-changed', want: 'only the target chart changes', have: changed });
  else if (changed.length === 1 && !charts.includes(changed[0])) mismatches.push({ part: 'wrong-drawing-changed', want: `the chart of ${extent.widthEmu}x${extent.heightEmu} EMU`, have: changed[0] });
  else if (target === undefined) mismatches.push({ part: 'target-chart', want: 'one chart that holds the request', have: holding.length ? 'several identical twins' : 'none holds it' });
  else {
    // an INLINE chart asked to be positioned with no wrap is made floating first: the product sets 'square' (implied by the position) -- the saved chart must hold it; a chart that was already floating keeps its wrap
    const was = before.drawings[target];
    const implied = req.wrap === undefined && (req.horizontal !== undefined || req.vertical !== undefined) && was.kind === 'inline';
    const eff = implied ? { ...req, wrap: 'square' } : req; wrapSource = req.wrap !== undefined ? 'explicit' : (implied ? 'implied-by-position' : null);
    for (const diff of holdsRequest(after.drawings[target], eff)) mismatches.push({ part: 'target', want: 'the requested wrap / position', have: diff });
    if (eff.wrap === undefined && changed.length === 1 && after.drawings[target].wrap !== was.wrap) mismatches.push({ part: 'target-wrap-changed-unrequested', want: was.wrap, have: after.drawings[target].wrap });
    const t = after.drawings[target];
    if (changed.length === 1 && (t.extent[0] !== before.drawings[target].extent[0] || t.extent[1] !== before.drawings[target].extent[1] || t.name !== before.drawings[target].name)) mismatches.push({ part: 'target-extent-or-name-changed', want: 'unchanged', have: 'changed' });
  }
  if (!same(before.texts, after.texts)) mismatches.push({ part: 'body-text', want: 'unchanged', have: 'changed' });
  const t = target !== undefined ? after.drawings[target] : null;
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: t ? { wrap: t.wrap, ...(wrapSource ? { wrapSource } : {}), horizontal: t.h, vertical: t.v } : null };
}

module.exports = { storedChartDrawings, storedChartPositionVerify, holdsRequest, EXTENT_TOLERANCE_EMU };
