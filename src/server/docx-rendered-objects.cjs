'use strict';

/**
 * GH #456 U1 (design: docs/GH456-U0-DOCX-RENDERED-PAGE-INDEX-AND-OBJECT-BOXES-DESIGN-20261124.md sections 2, 3, 5): the PURE core of `docx_rendered_objects` -- the PAIRING of the body elements of a DOCX (src/server/docx-body-structure.cjs) with a RENDER of the same bytes: the word boxes (#435), the image boxes and the vector paths (#436) per page.
 * NO process is spawned and nothing is read from disk or the network: arrays come in, plain objects go out.
 *
 * MEASURED facts this code stands on:
 *   U0c (SYNTHETIC renders): a paragraph is a run of words in the page word stream, in body order; a spill is one fragment per page; identical text pairs by order only; a text that differs resyncs forward and names the first mismatching token.
 *   U0d (the REAL Euro Office / DS render, 3 pages, capture 2026-11-24): the unpaired set of the order-blind prototype was NOT noise -- each had a measured cause, and each is a RULE here:
 *     a PAGE field renders the real page number, not its stored result            -> a FIELD is matched by its token COUNT, the render's value is reported (FIELD_RESULT_RENDERED)
 *     a footnote reference renders a mark token                                   -> an optional numeric mark after the reference (FOOTNOTE_MARK_RENDERED)
 *     a right tab with a dot leader renders the leader glued to the words          -> leader runs are split off the render words (TAB_LEADER_IN_RENDER)
 *     a numbered / bulleted paragraph renders a label that is no `w:t`             -> one optional leading label token (LIST_LABEL)
 *     both the inserted AND the deleted run of a tracked change are rendered       -> the reader keeps both, flagged TRACKED_CHANGES_IN_RENDER
 *     header / footer / footnote words are woven into each page's stream           -> the PAGE FURNITURE of the package is matched at the page edges and claimed
 *     the words of a shape / text box / group member are woven into the NEXT paragraph by position -> the DRAWING owns its text: located by the path it sits in, claimed BEFORE the body pairing
 *     the render's image order is the PAINT order (a picture behind the text is first), not the body order -> pictures pair by SIZE first, by reading order only among equal sizes (ORDER_ONLY)
 *     a text box drawn 150 pt wide where the DOCX says 160                          -> the size is REPORTED (SIZE_MISMATCH), the text anchor decides
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)`; they are ALWAYS echoed and overridable within BOUNDS. The geometry is the RENDERED INK of THIS engine at THIS render, not a property of the document.
 */

const { norm, expectedItems } = require('./docx-body-structure.cjs');
const { overlapMap } = require('./docx-overlap-map.cjs'); // GH #448 U1b
const Layout = require('./docx-furniture-layout.cjs');

const EMU_PER_PT = 12700;
const DEFAULT_THRESHOLDS = Object.freeze({
  sizePt: 2,      // (start) a rendered picture / shape size equals the DOCX extent within this
  containPt: 1,   // (start) a word belongs to a path when its centre is inside the path box grown by this
  arrowPt: 8,     // (start) a small closed polygon within this of a line end is its arrowhead
  minOverlapPt2: 1,       // (start) GH #448: two paired objects overlap when their rendered boxes share at least this area (pt^2); the GH #448 U0b capture measured a 0.45 pt^2 sub-threshold overlap as 0 on the render
  maxObjectsPerPage: 200, // (start) GH #448: a page with more paired objects compares the first N by the stable key and is named in `overlapsTruncated`
});
const BOUNDS = Object.freeze({ sizePt: [0.1, 10], containPt: [0, 10], arrowPt: [1, 30], minOverlapPt2: [0, 1000000], maxObjectsPerPage: [2, 2000] });
/** { ok, thresholds } | { ok:false, reason } -- an unknown key, a non-number or an out-of-bounds value is a refusal, never clamped */
function resolveThresholds(overrides) {
  const out = { ...DEFAULT_THRESHOLDS };
  if (overrides === undefined || overrides === null) return { ok: true, thresholds: Object.freeze(out) };
  if (typeof overrides !== 'object' || Array.isArray(overrides)) return { ok: false, reason: 'thresholds must be an object' };
  for (const [k, v] of Object.entries(overrides)) {
    if (!Object.prototype.hasOwnProperty.call(BOUNDS, k)) return { ok: false, reason: `thresholds.${k} is not a known threshold` };
    const [lo, hi] = BOUNDS[k];
    if (typeof v !== 'number' || !Number.isFinite(v) || v < lo || v > hi) return { ok: false, reason: `thresholds.${k} must be a number ${lo}..${hi}` };
    out[k] = v;
  }
  return { ok: true, thresholds: Object.freeze(out) };
}

const r2 = v => Math.round(v * 100) / 100;
const LEADER = /(\.{4,}|_{4,}|-{4,})/;
const LABEL_RE = /^(\d+[.)]|[A-Za-z][.)]|[•◦▪·*–-])$/;
const union = bs => [Math.min(...bs.map(b => b[0])), Math.min(...bs.map(b => b[1])), Math.max(...bs.map(b => b[2])), Math.max(...bs.map(b => b[3]))].map(r2);
const wordBox = w => [w.xMin, w.yMin, w.xMax, w.yMax];
const center = b => [(b[0] + b[2]) / 2, (b[1] + b[3]) / 2];
const inside = (pt, b, g) => pt[0] >= b[0] - g && pt[0] <= b[2] + g && pt[1] >= b[1] - g && pt[1] <= b[3] + g;

/** the page word streams -> entries { page, wi, tok, w, claim, leaderSplit, used }: a leader run is split off its word (or dropped alone) */
function buildStream(pages) {
  const s = [];
  for (const p of pages) {
    p.words.forEach((w, wi) => {
      const t = norm(w.text); if (!t) return;
      if (!LEADER.test(t)) { s.push({ page: p.page, wi, tok: t, w, claim: null, leaderSplit: false, used: false }); return; }
      const parts = t.split(LEADER).filter(x => x && !LEADER.test(x));
      if (!parts.length) { s.push({ page: p.page, wi, tok: '', w, claim: 'leader', leaderSplit: true, used: false }); return; }
      for (const tok of parts) s.push({ page: p.page, wi, tok, w, claim: null, leaderSplit: true, used: false });
    });
  }
  return s;
}

/** items vs the stream entries at `at` -> { ok, end, notes } | { ok:false, k, expected, got } */
function matchItems(items, entries, at) {
  let j = at; const notes = [];
  for (let k = 0; k < items.length; k += 1) {
    const it = items[k];
    if (it.t === 'word') {
      if (j < entries.length && entries[j].tok === it.v) { if (it.parts && it.parts.length > 1) notes.push({ k: 'nbsp', token: it.v, glued: true }); j += 1; continue; }
      // GH #457 U1b: no-break-spaced words drawn as separate word boxes (NBSP_SEPARATE: not observed on the real engine, which glues them), a word broken at a line end after its OWN hyphen (HYPHEN_IN_WORD: "well-" + "known", measured on the real engine),
      // and after a SOFT hyphen (SOFT_HYPHEN: "inter-" + "national", NOT observed on the real engine). The evidence is the exact concatenation; the first hit wins and the order below is fixed.
      if (it.parts && it.parts.length > 1 && it.parts.every((p, q) => j + q < entries.length && entries[j + q].tok === p)) { notes.push({ k: 'nbsp', token: it.v, glued: false }); j += it.parts.length; continue; }
      if (j + 1 < entries.length && entries[j].tok.endsWith('-') && entries[j].tok.slice(0, -1) + entries[j + 1].tok === it.v) { notes.push({ k: 'hyphen', kind: 'SOFT_HYPHEN', token: it.v }); j += 2; continue; }
      // a word drawn as CONSECUTIVE pieces whose concatenation is exactly the DOCX token: after its own hyphen (2 pieces, "well-" + "known": HYPHEN_IN_WORD) or broken by CHARACTERS because it is wider than its column (TOKEN_SPLIT_ACROSS_LINES: 23 + 19 characters of a 42-character
      // no-break-spaced run, measured on the real engine). At most 12 pieces; the concatenation has to stay a prefix of the token.
      let acc = ''; let split = 0;
      for (let q = 0; q < 12 && j + q < entries.length; q += 1) { acc += entries[j + q].tok; if (acc === it.v) { split = q + 1; break; } if (!it.v.startsWith(acc)) break; }
      if (split > 1) { notes.push({ k: 'hyphen', kind: split === 2 && entries[j].tok.endsWith('-') ? 'HYPHEN_IN_WORD' : 'TOKEN_SPLIT_ACROSS_LINES', token: it.v, pieces: split }); j += split; continue; }
      return { ok: false, k, expected: it.v, got: j < entries.length ? entries[j].tok : null };
    }
    if (it.t === 'field') { if (j + it.n > entries.length) return { ok: false, k, expected: `field ${it.instr} (${it.n} token)`, got: null }; const render = entries.slice(j, j + it.n).map(x => x.tok).join(' '); notes.push({ k: 'field', instr: it.instr, docx: it.v, render }); j += it.n; continue; }
    if (it.t === 'fnref') { if (j < entries.length && /^\d+$/.test(entries[j].tok)) { notes.push({ k: 'fnmark', id: it.id, render: entries[j].tok }); j += 1; } continue; }
  }
  return { ok: true, end: j, notes };
}
const countOf = items => items.reduce((a, it) => a + (it.t === 'word' ? 1 : it.t === 'field' ? it.n : 0), 0);

/**
 * GH #456 follow-up: the words of a page in POSITION order -- rows by y (words whose top is within half a word height of the row's first word share the row), a row left to right. The page-edge band (the footer at the bottom, the header at the top) is a matter of POSITION:
 * on a TABLE page pdftotext emits the last cells AFTER the footer, so the footer is not at the tail of the STREAM order -- but it is still the lowest row.
 */
function positionOrder(entries) {
  const sorted = [...entries].sort((a, b) => a.w.yMin - b.w.yMin || a.w.xMin - b.w.xMin); const rows = [];
  for (const e of sorted) { const row = rows[rows.length - 1]; if (row && e.w.yMin - row.top <= 0.5 * (row.h || 1)) row.items.push(e); else rows.push({ top: e.w.yMin, h: e.w.yMax - e.w.yMin, items: [e] }); }
  return rows.flatMap(r => r.items.sort((a, b) => a.w.xMin - b.w.xMin));
}

/** the page furniture of the package matched at the page edges: footer at the tail, the referenced footnotes before it, header at the head -- each claimed so the body pairing never sees it */
function claimFurniture(stream, pages, furniture, referencedFootnotes) {
  const found = [];
  for (const p of pages) {
    const live = () => stream.filter(e => e.page === p.page && !e.claim);
    // the footer: the tail of the STREAM order first (what the released core always did); when that does not match, the tail of the POSITION order (the lowest row) -- the match stays EXACT and has to reach the end
    for (const f of furniture.footers || []) {
      let claimed = false;
      for (const order of [live, () => positionOrder(live())]) {
        const l = order(); const at = l.length - countOf(f.items); if (at < 0) continue;
        const m = matchItems(f.items, l, at);
        if (m.ok && m.end === l.length) {
          // GH #424 U1f: parts of IDENTICAL text (two sections with their own, same-worded footers) match the SAME words -- the first one is claimed, the others are named as candidates so the section map can choose (furnitureRecords), never a silent first-match
          const cands = [f.part]; for (const g of furniture.footers || []) { if (g === f || cands.includes(g.part) || l.length - countOf(g.items) !== at) continue; const mg = matchItems(g.items, l, at); if (mg.ok && mg.end === l.length) cands.push(g.part); }
          l.slice(at).forEach(e => { e.claim = 'footer'; }); found.push({ page: p.page, kind: 'footer', part: f.part, ...(cands.length > 1 ? { candidateParts: cands } : {}), fields: m.notes.filter(n => n.k === 'field'), bboxPt: union(l.slice(at).map(e => wordBox(e.w))) }); claimed = true; break;
        }
      }
      if (claimed) break;
    }
    for (const id of referencedFootnotes) {
      const items = (furniture.footnotes || {})[id]; if (!items || !items.length) continue; const l = live();
      for (let at = l.length - countOf(items); at >= 0; at -= 1) { const m = matchItems(items, l, at); if (m.ok) { const from = at > 0 && /^\d+$/.test(l[at - 1].tok) ? at - 1 : at; l.slice(from, m.end).forEach(e => { e.claim = `footnote:${id}`; }); found.push({ page: p.page, kind: 'footnote', id, markClaimed: from < at }); break; } }
    }
    for (const h of furniture.headers || []) {
      let claimed = false;
      for (const order of [live, () => positionOrder(live())]) {
        const l = order(); const m = matchItems(h.items, l, 0);
        if (l.length && m.ok) {
          const cands = [h.part]; for (const g of furniture.headers || []) { if (g === h || cands.includes(g.part)) continue; const mg = matchItems(g.items, l, 0); if (mg.ok && mg.end === m.end) cands.push(g.part); } // GH #424 U1f: see the footer
          l.slice(0, m.end).forEach(e => { e.claim = 'header'; }); found.push({ page: p.page, kind: 'header', part: h.part, ...(cands.length > 1 ? { candidateParts: cands } : {}), bboxPt: union(l.slice(0, m.end).map(e => wordBox(e.w))) }); claimed = true; break;
        }
      }
      if (claimed) break;
    }
  }
  return found;
}

// ---- the drawings that are not pictures: a path of the render, found by SIZE and by the TEXT that sits in it ----------------------------------------------------------------------------
const tokensOf = s => norm(s).split(' ').filter(Boolean);
function wordsIn(stream, page, box, g) { return stream.filter(e => e.page === page && !e.claim && inside(center(wordBox(e.w)), box, g)); }
/** every token of `tokens` found (as a multiset) among the entries -> the matched entries | null */
function takeTokens(entries, tokens) { const pool = entries.slice(); const got = []; for (const t of tokens) { const i = pool.findIndex(e => e.tok === t); if (i < 0) return null; got.push(pool[i]); pool.splice(i, 1); } return got; }

function pairShapes({ elements, pages, stream, th }) {
  const jobs = []; const out = [];
  for (const e of elements) for (const d of e.drawings) {
    if (d.kind === 'picture') continue;
    if (d.kind === 'group') { const res = { element: e.index, docPr: d.docPr, kind: 'group', placement: d.placement, status: 'UNPAIRED', flags: [], docxSizePt: [r2(d.cx / EMU_PER_PT), r2(d.cy / EMU_PER_PT)], relativeHeight: d.relativeHeight === undefined ? null : d.relativeHeight, behindDoc: d.behindDoc === undefined ? null : d.behindDoc, children: [] }; d.children.forEach((c, ci) => jobs.push({ res, child: ci, cx: c.cx, cy: c.cy, prst: c.prst, text: c.text, line: c.prst === 'line' || c.prst === 'straightConnector1' })); out.push(res); continue; }
    const res = { element: e.index, docPr: d.docPr, kind: d.kind, placement: d.placement, status: 'UNPAIRED', flags: [], docxSizePt: [r2(d.cx / EMU_PER_PT), r2(d.cy / EMU_PER_PT)], relativeHeight: d.relativeHeight === undefined ? null : d.relativeHeight, behindDoc: d.behindDoc === undefined ? null : d.behindDoc, arrow: !!d.arrow };
    jobs.push({ res, child: null, cx: d.cx, cy: d.cy, prst: d.prst, text: d.text, line: d.kind === 'line' }); out.push(res);
  }
  const claimed = new Set(); const paths = pages.flatMap(p => (p.paths || []).map((pt, i) => ({ page: p.page, id: `p${p.page}-v${i}`, ...pt })));
  const sizeOk = (pt, j) => { const w = pt.bboxPt[2] - pt.bboxPt[0]; const h = pt.bboxPt[3] - pt.bboxPt[1]; return Math.abs(w - j.cx / EMU_PER_PT) <= th.sizePt && Math.abs(h - j.cy / EMU_PER_PT) <= th.sizePt; };
  const kindOk = (pt, j) => (j.line ? pt.shape === 'line' : pt.closed === true && pt.shape !== 'polygon');
  const anchor = (pt, j) => { if (!j.text) return null; const got = takeTokens(wordsIn(stream, pt.page, pt.bboxPt, th.containPt), tokensOf(j.text)); return got; };
  const take = (j, pt, flags, evidence) => {
    claimed.add(pt.id); const words = j.text ? anchor(pt, j) : null; if (words) words.forEach(w => { w.claim = `drawing:${j.res.docPr}`; });
    const rec = { page: pt.page, bboxPt: pt.bboxPt.map(r2), renderSizePt: [r2(pt.bboxPt[2] - pt.bboxPt[0]), r2(pt.bboxPt[3] - pt.bboxPt[1])], paintOrder: pt.order === undefined ? null : pt.order, evidence, flags };
    if (j.child === null) Object.assign(j.res, { status: 'PAIRED', page: rec.page, bboxPt: rec.bboxPt, renderSizePt: rec.renderSizePt, paintOrder: rec.paintOrder, evidence, flags: [...new Set([...j.res.flags, ...flags])] });
    else j.res.children[j.child] = { ...rec, text: j.text || null, status: 'PAIRED' };
    return rec;
  };
  const todo = new Set(jobs);
  // pass 1: textual drawings -- SIZE and TEXT ANCHOR agree; pass 2: textual -- the text anchor alone (the size is reported); pass 3: the drawings without text -- the size alone
  for (const pass of [1, 2, 3]) {
    for (const j of jobs) {
      if (!todo.has(j)) continue; if ((pass < 3) !== !!j.text) continue;
      const free = paths.filter(pt => !claimed.has(pt.id) && kindOk(pt, j));
      const sized = free.filter(pt => sizeOk(pt, j));
      if (pass === 1) { const both = sized.filter(pt => anchor(pt, j)); if (both.length === 1) { take(j, both[0], [], 'SIZE_AND_TEXT_ANCHOR'); todo.delete(j); } else if (both.length > 1) { j.res.flags.push('AMBIGUOUS_CANDIDATES'); } continue; }
      if (pass === 2) { const anch = free.filter(pt => anchor(pt, j)); if (anch.length === 1) { take(j, anch[0], ['SIZE_MISMATCH'], 'TEXT_ANCHOR'); todo.delete(j); } else if (anch.length > 1) j.res.flags.push('AMBIGUOUS_CANDIDATES'); continue; }
      if (sized.length === 1) { take(j, sized[0], [], 'SIZE_ONLY'); todo.delete(j); } else if (sized.length > 1) { j.res.flags.push('AMBIGUOUS_CANDIDATES'); j.res.candidates = sized.map(pt => pt.id); }
    }
  }
  for (const j of todo) { const f = j.res.flags; if (!f.includes('AMBIGUOUS_CANDIDATES') && !(j.res.children && j.res.children.some(Boolean))) f.push('NOT_RENDERED'); if (j.res.status === 'UNPAIRED' && f.includes('AMBIGUOUS_CANDIDATES')) j.res.status = 'AMBIGUOUS'; }
  for (const res of out) {
    if (res.kind === 'group') {
      const kids = res.children.filter(Boolean); const need = jobs.filter(j => j.res === res).length;
      if (kids.length === need && need > 0) { const b = union(kids.map(k => k.bboxPt)); Object.assign(res, { status: 'PAIRED', page: kids[0].page, bboxPt: b, renderSizePt: [r2(b[2] - b[0]), r2(b[3] - b[1])], paintOrder: (() => { const os = kids.map(k => k.paintOrder).filter(v => typeof v === 'number'); return os.length === kids.length ? { min: Math.min(...os), max: Math.max(...os) } : null; })(), evidence: 'MEMBER_UNION', flags: [...new Set([...res.flags, 'GROUP_BOX_IS_MEMBER_UNION'])] }); } else if (kids.length) { res.status = 'PARTIAL'; res.flags.push('GROUP_MEMBERS_MISSING'); }
    }
    if (res.kind === 'line' && res.status === 'PAIRED' && res.arrow) {
      const [x0, y0, x1, y1] = res.bboxPt; const ends = [[x0, y0], [x1, y1]];
      const head = paths.find(pt => !claimed.has(pt.id) && pt.page === res.page && pt.closed && pt.shape === 'polygon' && pt.bboxPt[2] - pt.bboxPt[0] <= 12 && ends.some(e => inside(center(pt.bboxPt), [e[0], e[1], e[0], e[1]], th.arrowPt)));
      if (head) { claimed.add(head.id); res.arrowheadBboxPt = head.bboxPt.map(r2); res.bboxPt = union([res.bboxPt, head.bboxPt]); }
    }
  }
  return { drawings: out.map(r => { const o = { ...r }; if (o.children) o.children = o.children.map(c => c || null); return o; }), claimedPaths: claimed };
}
// ---- THE PAIRING -----------------------------------------------------------------------------------------------------------------------------------------------------------------
/**
 * elements = readBody(...) (body order); furniture = readFurniture(...) ({ headers, footers, footnotes }); pages = [{ page, words, images, paths }] (reading order).
 * `margins` = { leftPt } (the page's left margin, optional): an ANCHORED picture whose horizontal position is relative to the column / margin is placed at margin + offset -- the evidence that breaks a tie between equal sizes.
 * -> { elements, pictures, drawings, pageIndex, furniture, unpairedRenderWords, unpairedRenderImages, renderPageCount }
 */
function pairRendered({ elements, furniture = { headers: [], footers: [], footnotes: {} }, pages, thresholds = DEFAULT_THRESHOLDS, margins = null, layout = null }) {
  const th = thresholds;
  const stream = buildStream(pages);
  const referenced = [...new Set(elements.flatMap(e => e.segments.filter(s => s.k === 'fnref').map(s => s.id)))];
  const furnitureFound = claimFurniture(stream, pages, furniture, referenced);
  const shapes = pairShapes({ elements, pages, stream, th });
  const live = stream.filter(e => !e.claim);
  const sig = e => expectedItems(e.segments).map(i => (i.t === 'word' ? i.v : i.t === 'field' ? `{${i.instr}}` : '^')).join(' ');
  const dup = elements.map(e => countOf(expectedItems(e.segments)) > 0 && elements.some(o => o !== e && sig(o) === sig(e)));
  let cur = 0; const res = [];
  const attempt = (e, items, at) => {
    if (e.numbered && at < live.length && LABEL_RE.test(live[at].tok)) { const m = matchItems(items, live, at + 1); if (m.ok) return { ...m, start: at, label: live[at].tok }; }
    const m = matchItems(items, live, at); return m.ok ? { ...m, start: at, label: null } : m;
  };
  for (const e of elements) {
    const items = expectedItems(e.segments); const r = { index: e.index, kind: e.kind, status: items.length ? 'UNPAIRED' : 'NO_TEXT', flags: [], fragments: [], lines: 0 };
    if (dup[e.index]) r.flags.push('ORDER_ONLY'); if (e.kind === 'table') r.flags.push('CELLS_DELEGATED_TO_452'); if (e.revisions) r.flags.push('TRACKED_CHANGES_IN_RENDER');
    if (items.length) {
      let got = attempt(e, items, cur); let first = null; if (!got.ok) { first = got; got = null; for (let j = cur + 1; j < live.length; j += 1) { const a = attempt(e, items, j); if (a.ok) { got = a; break; } } }
      if (got) {
        if (got.start > cur) r.flags.push('RENDER_WORDS_SKIPPED_BEFORE');
        const mine = live.slice(got.start, got.end); mine.forEach(x => { x.used = true; });
        const byPage = new Map(); for (const x of mine) { if (!byPage.has(x.page)) byPage.set(x.page, []); byPage.get(x.page).push(x.w); }
        for (const [pg, ws] of byPage) r.fragments.push({ page: pg, bboxPt: union(ws.map(wordBox)), lines: new Set(ws.map(w => Math.round(w.yMin))).size });
        r.lines = r.fragments.reduce((a, f) => a + f.lines, 0); r.status = byPage.size > 1 ? 'PAIRED_SPILLS' : 'PAIRED'; cur = got.end;
        if (got.label) { r.flags.push('LIST_LABEL'); r.label = got.label; }
        const fields = got.notes.filter(n => n.k === 'field'); if (fields.length) { r.fields = fields; if (fields.some(f => f.docx !== f.render)) r.flags.push('FIELD_RESULT_RENDERED'); }
        for (const kind of ['HYPHEN_IN_WORD', 'SOFT_HYPHEN', 'TOKEN_SPLIT_ACROSS_LINES']) if (got.notes.some(n => n.k === 'hyphen' && n.kind === kind)) r.flags.push(kind); if (got.notes.some(n => n.k === 'nbsp')) r.flags.push('NBSP_WORDS');
        if (got.notes.some(n => n.k === 'fnmark')) r.flags.push('FOOTNOTE_MARK_RENDERED'); if (mine.some(x => x.leaderSplit)) r.flags.push('TAB_LEADER_IN_RENDER');
      } else { r.flags.push('TEXT_MISMATCH'); r.firstMismatch = { item: first.k, expected: first.expected, got: first.got }; }
    }
    res.push(r);
  }
  // pictures: by SIZE first (the render order is the PAINT order), by reading order only among equal sizes
  const docxPics = elements.flatMap(e => e.drawings.filter(d => d.kind === 'picture').map(d => ({ element: e.index, d, inTable: e.kind === 'table' })));
  const imgs = pages.flatMap(p => (p.images || []).map((im, i) => ({ page: p.page, id: `p${p.page}-i${i}`, bboxPt: im.bboxPt, order: im.order }))); const usedImg = new Set(); const picOut = new Map(); const eliminable = new Set();
  const wh = im => [im.bboxPt[2] - im.bboxPt[0], im.bboxPt[3] - im.bboxPt[1]]; const dsz = p => [p.d.cx / EMU_PER_PT, p.d.cy / EMU_PER_PT];
  const sizeMatch = (p, im) => { const [w, h] = wh(im); const [dw, dh] = dsz(p); return Math.abs(w - dw) <= th.sizePt && Math.abs(h - dh) <= th.sizePt; };
  const readingOrder = (a, b) => a.page - b.page || a.bboxPt[1] - b.bboxPt[1] || a.bboxPt[0] - b.bboxPt[0];
  // GH #464 U1a: the page furniture of the SAVED package -- the section / variant of each page, the boxes, the header / footer pictures (a logo) paired by size BEFORE the body pictures so a same-size body picture keeps its own pairing
  const furnitureOut = layout ? furnitureRecords({ found: furnitureFound, layout, furniture, elements, res, pages, imgs, usedImg, th, wh }) : furnitureFound;
  const putPic = (p, im, flags) => { usedImg.add(im.id); picOut.set(p, { element: p.element, docPr: p.d.docPr, placement: p.d.placement, status: 'PAIRED', flags, page: im.page, bboxPt: im.bboxPt.map(r2), docxSizePt: dsz(p).map(r2), renderSizePt: wh(im).map(r2), paintOrder: im.order === undefined ? null : im.order, relativeHeight: p.d.relativeHeight === undefined ? null : p.d.relativeHeight, behindDoc: p.d.behindDoc === undefined ? null : p.d.behindDoc }); };
  for (let progress = true; progress;) { progress = false; for (const p of docxPics) { if (picOut.has(p)) continue; const c = imgs.filter(im => !usedImg.has(im.id) && sizeMatch(p, im)); if (c.length === 1) { putPic(p, c[0], []); progress = true; } } }
  // equal sizes: an ANCHORED picture placed relative to the column / margin is found by margin + offset (ANCHOR_OFFSET); the same-size picture that is then alone is paired by ELIMINATION
  if (margins) for (const p of docxPics) {
    if (picOut.has(p) || p.d.placement !== 'anchor' || !p.d.posH || p.d.posH.offsetEmu === null || !['column', 'margin'].includes(p.d.posH.from)) continue;
    const c = imgs.filter(im => !usedImg.has(im.id) && sizeMatch(p, im)); const want = margins.leftPt + p.d.posH.offsetEmu / EMU_PER_PT; const near = c.filter(im => Math.abs(im.bboxPt[0] - want) <= th.sizePt);
    if (c.length > 1 && near.length === 1) { putPic(p, near[0], ['ANCHOR_OFFSET']); eliminable.add(p); }
  }
  for (const p of docxPics) { if (picOut.has(p) || eliminable.size === 0) continue; const c = imgs.filter(im => !usedImg.has(im.id) && sizeMatch(p, im)); const sibling = docxPics.some(q => q !== p && eliminable.has(q) && Math.abs(q.d.cx - p.d.cx) <= th.sizePt * EMU_PER_PT && Math.abs(q.d.cy - p.d.cy) <= th.sizePt * EMU_PER_PT); if (sibling && c.length === 1) putPic(p, c[0], ['BY_ELIMINATION']); }
  for (const p of docxPics) { if (picOut.has(p)) continue; const c = imgs.filter(im => !usedImg.has(im.id) && sizeMatch(p, im)).sort(readingOrder); if (c.length >= 1) putPic(p, c[0], ['ORDER_ONLY', 'SAME_SIZE_CANDIDATES']); }
  for (const p of docxPics) { if (picOut.has(p)) continue; const c = imgs.filter(im => !usedImg.has(im.id)).sort(readingOrder); if (c.length) putPic(p, c[0], ['ORDER_ONLY', 'SIZE_MISMATCH']); else picOut.set(p, { element: p.element, docPr: p.d.docPr, placement: p.d.placement, status: 'UNPAIRED', flags: ['NOT_RENDERED'] }); }
  const pictures = docxPics.map(p => ({ ...picOut.get(p), ...(p.inTable ? { flags: [...new Set([...picOut.get(p).flags, 'PICTURE_IN_TABLE_CELL'])] } : {}) }));
  for (const rec of res) rec.confidence = confidenceOf(rec);
  const unpairedRenderWords = live.filter(x => !x.used).map(x => ({ page: x.page, text: x.w.text, bboxPt: wordBox(x.w).map(r2) }));
  // GH #424 U1b: the PRINTED page number (the render's PAGE field of the claimed footer / header) next to the number the SAVED package PREDICTS (section start + stored start + fmt)
  const numbersOf = pageNumbersOf({ layout, elements, res, pages, furnitureOut });
  // GH #448 U1b: the rendered OVERLAP map of the paired pictures and drawings (the stored stacking and the rendered paint order are on the records, U1a)
  const overlap = overlapMap({ pictures, drawings: shapes.drawings, thresholds: { minOverlapPt2: th.minOverlapPt2, maxObjectsPerPage: th.maxObjectsPerPage } });
  const pageIndex = pages.map(p => ({ page: p.page, overlapCount: overlap.overlaps.filter(o => o.page === p.page).length, ...(numbersOf ? { pageNumber: numbersOf.get(p.page) } : {}), elements: res.filter(r => r.fragments.some(f => f.page === p.page)).map(r => r.index), pictures: pictures.filter(x => x.page === p.page).map(x => ({ element: x.element, docPr: x.docPr })), drawings: shapes.drawings.filter(x => x.page === p.page).map(x => ({ element: x.element, docPr: x.docPr })) }));
  return { elements: res, pictures, drawings: shapes.drawings, overlaps: overlap.overlaps, overlapsNotCompared: overlap.notCompared, overlapsTruncated: overlap.truncated, pageIndex, furniture: furnitureOut, unpairedRenderWords, unpairedRenderImages: imgs.filter(im => !usedImg.has(im.id)).map(im => ({ page: im.page, bboxPt: im.bboxPt })), renderPageCount: pages.length };
}

/**
 * GH #424 U1b: the page-number answer of every rendered page (PURE) -> Map(page -> { printed, predicted, predictedNumber, format, source, equal, ... }) | null (no layout read: the field is then absent, not guessed).
 * `printed` = the `render` token of the first PAGE field the footer (then the header) claimed on the page, verbatim (a roman token stays roman); null + `printedReason` when no PAGE field was claimed. `predicted` = the number the saved package gives that page, FORMATTED by the section's stored fmt (null + `predictedReason`
 * when the package cannot decide: a section break type this rule does not model, an unrendered section start, an unknown format). `source`: 'render+package' | 'render' | 'package' | 'none'. `equal`: true / false, or null when a side is missing -- a comparison of two readings, never a verdict on which is right.
 */
function pageNumbersOf({ layout, elements, res, pages, furnitureOut }) {
  if (!layout) return null;
  const firstPageAfter = idx => { for (const r of res) if (r.index > idx && r.fragments.length) return r.fragments[0].page; return null; };
  const starts = Layout.sectionStarts(layout, elements.filter(e => e.closesSection).map(e => firstPageAfter(e.index)), pages.length);
  const pred = Layout.pageNumbers(layout, starts, pages.length);
  const out = new Map();
  for (const p of pages) {
    let printed = null; let printedPart = null;
    for (const kind of ['footer', 'header']) {
      for (const f of furnitureOut.filter(x => x.page === p.page && x.kind === kind)) {
        const fld = (f.fields || []).find(q => /^\s*PAGE\b/i.test(String(q.instr))); if (fld && typeof fld.render === 'string' && fld.render !== '') { printed = fld.render; printedPart = f.part; break; }
      }
      if (printed !== null) break;
    }
    const q = pred.ok ? pred.pages[p.page - 1] : null; const predicted = q ? q.formatted : null;
    const rec = { printed, predicted, ...(q && predicted !== null ? { predictedNumber: q.number, format: q.fmt } : {}), source: printed !== null && predicted !== null ? 'render+package' : (printed !== null ? 'render' : (predicted !== null ? 'package' : 'none')), equal: printed !== null && predicted !== null ? printed === predicted : null };
    if (printed !== null) rec.printedPart = printedPart; else rec.printedReason = 'NO_PAGE_FIELD_CLAIMED';
    if (predicted === null) rec.predictedReason = pred.ok ? 'UNKNOWN_FORMAT' : pred.reason;
    out.set(p.page, rec);
  }
  return out;
}

/**
 * GH #464 U1a: the furniture records of the page, enriched from the SAVED package (PURE). Per claimed record: `section`, `variant` (the variant of the part the text matched), `expectedVariant` (the package's own rule for that page) and `VARIANT_UNEXPECTED` when they differ; a page the rule cannot decide says `null` and `variantReason`.
 * A header / footer part the package expects on a page but that has NO text (a logo-only part) is added as a record with `bboxPt: null`. The part's drawings (logos) are paired by SIZE with the unused page images in the header / footer BAND (top / bottom 30 % of the page frame): `images: [{ bboxPt, renderSizePt, docxSizePt, flags }]`.
 */
function furnitureRecords({ found, layout, furniture, elements, res, pages, imgs, usedImg, th, wh }) {
  const firstPageAfter = idx => { for (const r of res) if (r.index > idx && r.fragments.length) return r.fragments[0].page; return null; };
  const ends = elements.filter(e => e.closesSection).map(e => firstPageAfter(e.index));
  const starts = Layout.sectionStarts(layout, ends, pages.length); const numbers = Layout.pageNumbers(layout, starts, pages.length); const withText = new Set([...(furniture.headers || []), ...(furniture.footers || [])].map(x => x.part));
  const variantOfPart = (kind, part, section) => { const order = section === null ? layout.sections.map((_s, i) => i) : [section]; for (const k of order) for (const v of ['default', 'first', 'even']) { const slot = Layout.slotOf(layout, k, kind, v); if (slot.part === part) return { variant: v, section: k, inherited: slot.inherited }; } return null; };
  const out = found.map(f => {
    if (f.kind !== 'header' && f.kind !== 'footer') return f;
    const rule = Layout.pageRule(layout, starts, f.page, numbers);
    // GH #424 U1f: parts of identical text -- the part is the one the page's SECTION shows for the variant the package expects (own or inherited slot); when the section map does not decide, the row says AMBIGUOUS_PART_TEXT (and which parts), never a silently chosen first one
    let part = f.part; let ambiguous = false;
    if (f.candidateParts) { const want = rule.variant && rule.section !== null ? Layout.slotOf(layout, rule.section, f.kind, rule.variant).part : null; if (want && f.candidateParts.includes(want)) part = want; else ambiguous = true; }
    const own = ambiguous ? null : variantOfPart(f.kind, part, rule.section);
    const flags = rule.variant && own && own.variant !== rule.variant ? ['VARIANT_UNEXPECTED'] : [];
    const reason = ambiguous ? 'AMBIGUOUS_PART_TEXT' : (rule.reason || (!own && rule.section !== null ? 'PART_NOT_IN_PAGE_SECTION' : null));
    return { ...f, part, ...(ambiguous && rule.reason ? { sectionMapReason: rule.reason } : {}), ...(f.candidateParts && !ambiguous ? { partResolvedBy: 'SECTION_SLOT' } : {}), section: rule.section !== null ? rule.section : (own ? own.section : null), variant: own ? own.variant : null, expectedVariant: rule.variant, ...(reason ? { variantReason: reason } : {}), ...(own && own.inherited ? { inherited: true } : {}), ...(flags.length ? { flags } : {}) };
  });
  for (const p of pages) for (const kind of ['header', 'footer']) {
    if (out.some(f => f.page === p.page && f.kind === kind)) continue;
    const rule = Layout.pageRule(layout, starts, p.page, numbers); if (!rule.variant) continue;
    const slot = Layout.slotOf(layout, rule.section, kind, rule.variant); if (!slot.part || withText.has(slot.part) || !(layout.partDrawings[slot.part] || []).length) continue;
    out.push({ page: p.page, kind, part: slot.part, bboxPt: null, section: rule.section, variant: rule.variant, expectedVariant: rule.variant, ...(slot.inherited ? { inherited: true } : {}), flags: ['NO_TEXT_CLAIMED'] });
  }
  for (const f of out) {
    const draws = f.kind === 'header' || f.kind === 'footer' ? layout.partDrawings[f.part] || [] : []; const pg = pages.find(x => x.page === f.page); if (!draws.length || !pg || !(pg.heightPt > 0)) continue;
    const inBand = im => { const cy = (im.bboxPt[1] + im.bboxPt[3]) / 2; return f.kind === 'header' ? cy <= 0.3 * pg.heightPt : cy >= 0.7 * pg.heightPt; };
    const images = [];
    for (const d of draws) {
      const c = imgs.filter(im => im.page === f.page && !usedImg.has(im.id) && inBand(im) && Math.abs(wh(im)[0] - d.cx / EMU_PER_PT) <= th.sizePt && Math.abs(wh(im)[1] - d.cy / EMU_PER_PT) <= th.sizePt).sort((a, b) => a.bboxPt[1] - b.bboxPt[1] || a.bboxPt[0] - b.bboxPt[0]);
      if (!c.length) continue; usedImg.add(c[0].id); images.push({ bboxPt: c[0].bboxPt.map(r2), renderSizePt: wh(c[0]).map(r2), docxSizePt: [r2(d.cx / EMU_PER_PT), r2(d.cy / EMU_PER_PT)], flags: c.length > 1 ? ['ORDER_ONLY', 'SAME_SIZE_CANDIDATES'] : [] });
    }
    if (images.length) f.images = images;
  }
  return out;
}

const LOW_FLAGS = new Set(['TEXT_MISMATCH', 'NOT_RENDERED']);
const MEDIUM_FLAGS = new Set(['ORDER_ONLY', 'RENDER_WORDS_SKIPPED_BEFORE', 'CELLS_DELEGATED_TO_452', 'FIELD_RESULT_RENDERED', 'TRACKED_CHANGES_IN_RENDER']);
/** categorical (design 3.8): HIGH = PAIRED / PAIRED_SPILLS with no flag below; MEDIUM = a MEDIUM flag; LOW = UNPAIRED / a LOW flag. The basis is listed. */
function confidenceOf(r) {
  if (r.status === 'NO_TEXT') return { level: 'NONE', basis: ['no text in the element: nothing to anchor a box'] };
  if (r.status !== 'PAIRED' && r.status !== 'PAIRED_SPILLS') return { level: 'LOW', basis: [`status ${r.status}`, ...r.flags.filter(f => LOW_FLAGS.has(f)).map(f => `flag ${f}`)] };
  const med = r.flags.filter(f => MEDIUM_FLAGS.has(f)); if (med.length) return { level: 'MEDIUM', basis: med.map(f => `flag ${f}`) };
  return { level: 'HIGH', basis: ['every token paired in body order', 'no ambiguity flag'] };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, buildStream, matchItems, pairRendered, confidenceOf };
