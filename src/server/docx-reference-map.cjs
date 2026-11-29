'use strict';

/**
 * GH #465 U1 (design: docs/GH465-U0-REFERENCE-REGION-TO-DOCX-OBJECT-MAP-DESIGN-20261124.md, section 12): the PURE core of `docx_reference_map` -- the correspondence between the objects of a REFERENCE PDF and the objects of the DOCX render, keyed by the DOCX body element.
 *
 * WHAT THE REAL DS CAPTURE (2026-11-24) FORCED, and why this is NOT the U0c region reader: the U0c prototype cut the reference text into BLOCKS by the gap between lines. On the real engine the paragraph step (18.65 pt) and the line step (12.65 pt) are so close that a whole page body
 * became ONE region (21 regions -> 4 MAPPED on the target's OWN render, the noise-free control). A region cut by geometry cannot be mapped to one element. The reference is therefore read the way the landed #456 pairing reads a render: the DOCX body elements CONSUME the reference words in body order
 * (text anchor + type; a page-spilling paragraph is one element with two fragments; the header / footer / footnote are claimed as furniture; a table goes through the #452 pairing; a picture by size). The map is the JOIN of two answers of the SAME landed assembly: the REFERENCE render paired with the DOCX body
 * (source coordinates), and the TARGET render paired with the same body (post-render coordinates). The key is the body element -- text anchor + type + geometry, never position alone.
 *
 * `target` and `reference` are the `assemble()` results of src/server/docx-rendered-objects-tool.cjs ({ ok, elements, pictures, drawings, furniture, unpairedRenderWords, pageCount, ... }); `body` is the body reader's elements (for the token hash). PURE: plain objects in, plain objects out.
 * Status is NAMED, never a guess: MAPPED | NO_TEXT | AMBIGUOUS | PARTIAL | UNMAPPED (reason: TEXT_DIFFERS | NOT_IN_REFERENCE | NOT_RENDERED_IN_REFERENCE | NOT_RENDERED_IN_TARGET | NOT_RENDERED_IN_BOTH | NOT_IN_TARGET | NO_ELEMENT).
 */

const crypto = require('node:crypto');

const r2 = v => Math.round(v * 100) / 100;
/** (start) each one named where it is used; bounded; the effective values are always echoed */
const DEFAULTS = Object.freeze({ outlierPt: 6, splitShare: 0.3 });
const BOUNDS = Object.freeze({ outlierPt: [0.5, 100], splitShare: [0.05, 1] });
const LEVELS = Object.freeze({ HIGH: 3, MEDIUM: 2, LOW: 1 });
const norm = s => String(s).normalize('NFC').replace(/[ ­]/g, ' ').replace(/\s+/g, ' ').trim();
const tokensOf = s => norm(s).split(' ').filter(Boolean);
const sha8 = toks => crypto.createHash('sha256').update(toks.join(' ')).digest('hex').slice(0, 8);
const median = a => { const s = [...a].sort((x, y) => x - y); return s.length ? (s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2) : 0; };
const area = b => Math.max(0, b[2] - b[0]) * Math.max(0, b[3] - b[1]);
const inter = (a, b) => area([Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])]);
const uniq = a => [...new Set(a)];

function resolveThresholds(t) {
  const out = { ...DEFAULTS };
  if (t === undefined || t === null) return { ok: true, thresholds: out };
  if (typeof t !== 'object' || Array.isArray(t)) return { ok: false, reason: 'thresholds must be an object' };
  for (const k of Object.keys(t)) {
    if (!(k in DEFAULTS)) return { ok: false, reason: `unknown threshold "${k}" (known: ${Object.keys(DEFAULTS).join(', ')})` };
    const [lo, hi] = BOUNDS[k]; const v = t[k];
    if (typeof v !== 'number' || !Number.isFinite(v) || v < lo || v > hi) return { ok: false, reason: `threshold "${k}" must be a number in [${lo}, ${hi}]` };
    out[k] = v;
  }
  return { ok: true, thresholds: out };
}

/** the stable identity of a body element: the body index (volatile: an inserted paragraph shifts it) + the kind + the token hash (stable while the text is) */
const idOf = el => ({ bodyIndex: el.index, kind: el.kind, tokenHash: sha8(tokensOf(el.text || '')) });
const levelOf = (...cs) => { const ls = cs.filter(Boolean).map(c => c.level).filter(l => LEVELS[l]); return ls.length ? ls.sort((a, b) => LEVELS[a] - LEVELS[b])[0] : 'LOW'; };
const fragsOf = e => (e && Array.isArray(e.fragments) ? e.fragments.map(f => ({ page: f.page, bboxPt: f.bboxPt })) : []);
const PAIRED = new Set(['PAIRED', 'PAIRED_SPILLS']);
const OPEN = 100000; // an open end of a search box (the page frame is not part of the #456 answer)

/** the relation of ONE element: both sides read, the flags that say HOW they differ (never a verdict on which is right) */
function elementRecord(el, r, t) {
  const rf = fragsOf(r); const tf = fragsOf(t); const flags = uniq([...(r ? r.flags || [] : []), ...(t ? t.flags || [] : [])].filter(f => f === 'ORDER_ONLY' || f === 'CELLS_DELEGATED_TO_452' || f === 'RENDER_UNAVAILABLE' || /^CELL_/.test(f)));
  const rec = { index: el.index, kind: el.kind, id: idOf(el), status: null, flags, reference: { status: r ? r.status : 'MISSING', fragments: rf }, target: { status: t ? t.status : 'MISSING', fragments: tf } };
  if (!r || !t) { rec.status = 'UNMAPPED'; rec.reason = !r ? 'NOT_IN_REFERENCE' : 'NOT_RENDERED_IN_TARGET'; return rec; }
  if (r.status === 'NO_TEXT' && t.status === 'NO_TEXT') { rec.status = 'NO_TEXT'; return rec; }
  if (r.status === 'AMBIGUOUS') { rec.status = 'AMBIGUOUS'; rec.reason = 'REFERENCE_AMBIGUOUS'; rec.reference.evidence = r.evidence || null; return rec; }
  if (r.status === 'PARTIAL') { rec.status = 'PARTIAL'; rec.reason = 'REFERENCE_PARTIAL'; return rec; }
  if (!PAIRED.has(r.status)) {
    rec.status = 'UNMAPPED';
    if (r.firstMismatch || (r.flags || []).includes('TEXT_MISMATCH')) { rec.reason = 'TEXT_DIFFERS'; if (r.firstMismatch) rec.firstMismatch = r.firstMismatch; }
    else rec.reason = (r.flags || []).includes('NOT_RENDERED') ? 'NOT_RENDERED_IN_REFERENCE' : 'NOT_IN_REFERENCE';
    return rec;
  }
  if (!PAIRED.has(t.status)) { rec.status = 'UNMAPPED'; rec.reason = 'NOT_RENDERED_IN_TARGET'; return rec; }
  rec.status = 'MAPPED';
  rec.confidence = { level: levelOf(r.confidence, t.confidence), basis: uniq([...(r.confidence ? r.confidence.basis || [] : []), ...(t.confidence ? t.confidence.basis || [] : [])]) };
  if (rf.length !== tf.length) rec.flags.push(rf.length > tf.length ? 'SPLIT_IN_REFERENCE' : 'SPLIT_IN_TARGET');
  const samePages = rf.length === tf.length && rf.every((f, i) => f.page === tf[i].page);
  if (!samePages && rf.length && tf.length && (rf.length !== tf.length || rf.some((f, i) => f.page !== tf[i].page))) rec.flags.push('PAGE_DIFFERS');
  if (rf.length && rf.length === tf.length && samePages) rec.deltaPt = rf.map((f, i) => [r2(tf[i].bboxPt[0] - f.bboxPt[0]), r2(tf[i].bboxPt[1] - f.bboxPt[1])]);
  if (rf.length === 1 && tf.length === 1 && rf[0].page === tf[0].page && !rec.flags.includes('CELLS_DELEGATED_TO_452')) rec.wholeElementPair = true;
  return rec;
}

/** a picture / drawing of the DOCX: the reference side and the target side joined by (element, docPr) */
function objectRecord(kind, r, t) {
  const base = r || t; const rec = { kind, element: base.element, docPr: base.docPr, status: null, flags: uniq([...(r ? r.flags || [] : []), ...(t ? t.flags || [] : [])].filter(f => f === 'ORDER_ONLY' || f === 'SAME_SIZE_CANDIDATES' || f === 'BY_ELIMINATION' || f === 'ANCHOR_OFFSET' || f === 'GROUP_BOX_IS_MEMBER_UNION')), docxSizePt: base.docxSizePt || null };
  const side = x => (x ? { status: x.status, page: x.page === undefined ? null : x.page, bboxPt: x.bboxPt || null, ...(x.evidence ? { evidence: x.evidence } : {}) } : { status: 'MISSING', page: null, bboxPt: null });
  rec.reference = side(r); rec.target = side(t);
  const rp = r && r.status === 'PAIRED'; const tp = t && t.status === 'PAIRED';
  if (rp && tp) { rec.status = 'MAPPED'; if (rec.reference.page !== rec.target.page) rec.flags.push('PAGE_DIFFERS'); else if (rec.reference.bboxPt && rec.target.bboxPt) rec.deltaPt = [r2(rec.target.bboxPt[0] - rec.reference.bboxPt[0]), r2(rec.target.bboxPt[1] - rec.reference.bboxPt[1])]; return rec; }
  rec.status = 'UNMAPPED';
  const nr = x => !x || (x.flags || []).includes('NOT_RENDERED');
  rec.reason = !rp && !tp ? (nr(r) && nr(t) ? 'NOT_RENDERED_IN_BOTH' : 'NOT_IN_REFERENCE') : !rp ? (nr(r) ? 'NOT_RENDERED_IN_REFERENCE' : 'NOT_IN_REFERENCE') : 'NOT_RENDERED_IN_TARGET';
  return rec;
}

/**
 * the reference words no element claimed. The #456 answer lists them as `{ page, text }` ONLY (no box), so a leftover is reported per PAGE with its tokens and count, never with an invented box.
 * Words the answer lists although another object OWNS them are subtracted first (a multiset, per page): the cell words of a MAPPED table (the #452 pairing consumed them; the body text of the table names them) and the words of an element the reference text does not pair
 * (TEXT_DIFFERS / NOT_IN_REFERENCE: its own tokens, on the pages of its between-neighbours search box). What stays is what NO element of the body explains.
 */
function leftoverByPage(unpaired, elements, body, docxTables) {
  const tableEls = body.filter(e => e.kind === 'table'); const tokensOfTable = ord => (Array.isArray(docxTables) && docxTables.length === tableEls.length ? docxTables[ord].rows.flatMap(r => r.cells.map(c => c.text || '')).join(' ') : (tableEls[ord] || {}).text || '');
  const byPage = new Map(); for (const w of unpaired) { if (!byPage.has(w.page)) byPage.set(w.page, []); byPage.get(w.page).push(norm(w.text)); }
  const take = (page, toks) => { const list = byPage.get(page); if (!list) return; for (const t of toks) { const i = list.indexOf(t); if (i >= 0) list.splice(i, 1); } };
  for (const e of elements) {
    const toks = e.kind === 'table' ? tokensOf(tokensOfTable(tableEls.findIndex(t => t.index === e.index))) : tokensOf((body[e.index] || {}).text || '');
    if (e.kind === 'table' && e.status === 'MAPPED') for (const f of e.reference.fragments) take(f.page, toks);
    else if (e.status === 'UNMAPPED' && (e.reason === 'TEXT_DIFFERS' || e.reason === 'NOT_IN_REFERENCE')) for (const sb of e.reference.searchBoxes || []) take(sb.page, toks);
  }
  const regions = [...byPage.entries()].filter(([, l]) => l.length).sort((a, b) => a[0] - b[0]).map(([page, l], i) => ({ id: `L${i + 1}`, status: 'UNMAPPED', reason: 'NO_ELEMENT', page, bboxPt: null, wordCount: l.length, tokens: l.slice(0, 12) }));
  return { count: regions.reduce((n, r) => n + r.wordCount, 0), listed: unpaired.length, regions };
}

/**
 * mapReference({ body, docxTables?, target, reference, thresholds }) -> the map | a refusal { ok:false, code, reason }.
 * The page pairing is the IDENTITY (reference page n <-> target page n); a different page count is NAMED (`pages.status: COUNT_DIFFERS`, the unpaired pages listed), never an error: every element carries both its reference and its target pages.
 */
function mapReference({ body, docxTables, target, reference, thresholds }) {
  const rt = resolveThresholds(thresholds); if (!rt.ok) return { ok: false, code: 'BAD_REQUEST', reason: rt.reason };
  const th = rt.thresholds;
  if (!Array.isArray(body) || !target || !reference || target.ok !== true || reference.ok !== true) return { ok: false, code: 'BAD_REQUEST', reason: 'body, an ok target answer and an ok reference answer are required' };
  if (target.bodyElementCount !== body.length || reference.bodyElementCount !== body.length) return { ok: false, code: 'BAD_REQUEST', reason: `the answers read ${reference.bodyElementCount} / ${target.bodyElementCount} body elements, the body has ${body.length}` };
  const byIndex = list => new Map((list || []).map(e => [e.index, e]));
  const rEls = byIndex(reference.elements); const tEls = byIndex(target.elements);
  const elements = body.map(el => elementRecord(el, rEls.get(el.index), tEls.get(el.index)));
  const key = x => `${x.element}:${x.docPr}`;
  const objs = (kind, rl, tl) => { const tm = new Map((tl || []).map(x => [key(x), x])); const rm = new Map((rl || []).map(x => [key(x), x])); return uniq([...rm.keys(), ...tm.keys()]).sort((a, b) => { const [ae, ad] = a.split(':').map(Number); const [be, bd] = b.split(':').map(Number); return ae - be || ad - bd; }).map(k => objectRecord(kind, rm.get(k), tm.get(k))); };
  const pictures = objs('picture', reference.pictures, target.pictures); const drawings = objs('drawing', reference.drawings, target.drawings);
  // GH #464 U1b: the furniture joins by page + kind + part (as before) AND carries the GEOMETRY and the VARIANT: `deltaPt` = the target's box origin minus the reference's (the element convention), `variant` = what each side's page shows (the saved package's own rule, GH #464 U1a), `imageDeltaPt` per paired header / footer picture
  const tFurn = target.furniture || [];
  const furniture = (reference.furniture || []).map(f => {
    const same = x => x.kind === f.kind && x.part === f.part && (f.id === undefined || x.id === f.id);
    const tp = tFurn.filter(same).map(x => x.page); const t = tFurn.find(x => same(x) && x.page === f.page) || tFurn.find(same);
    const rec = { page: f.page, kind: f.kind, part: f.part, ...(f.id !== undefined ? { id: f.id } : {}), status: tp.length ? 'MAPPED' : 'UNMAPPED', ...(tp.length ? { targetPages: tp } : { reason: 'NOT_IN_TARGET' }) };
    if (!t) return rec; const flags = [];
    const box = x => (Array.isArray(x.bboxPt) && x.bboxPt.length === 4 ? x.bboxPt : null);
    if (t.page !== f.page) flags.push('PAGE_DIFFERS');
    else if (box(f) && box(t)) { rec.deltaPt = [r2(box(t)[0] - box(f)[0]), r2(box(t)[1] - box(f)[1])]; if (Math.max(Math.abs(rec.deltaPt[0]), Math.abs(rec.deltaPt[1])) > th.outlierPt) flags.push('GEOMETRY_OUTLIER'); }
    if (t.page === f.page && Array.isArray(f.images) && Array.isArray(t.images) && f.images.length === t.images.length) rec.imageDeltaPt = f.images.map((im, i) => [r2(t.images[i].bboxPt[0] - im.bboxPt[0]), r2(t.images[i].bboxPt[1] - im.bboxPt[1])]);
    if (f.variant !== undefined || t.variant !== undefined) { rec.variant = { reference: f.variant === undefined ? null : f.variant, target: t.variant === undefined ? null : t.variant }; if (rec.variant.reference && rec.variant.target && rec.variant.reference !== rec.variant.target) flags.push('VARIANT_MISMATCH'); }
    if (flags.length) rec.flags = flags;
    return rec;
  });
  // GH #424 U1b: the PRINTED page number of each page on both sides (the render's PAGE field, `pageIndex[].pageNumber` of docx_rendered_objects), joined by the page IDENTITY; a pair that differs is flagged PAGE_NUMBER_DIFFERS (a comparison, never a verdict on which side is right), a page one side did not read is NOT_MEASURED
  const pnOf = (a, page) => { const x = (a.pageIndex || []).find(q => q.page === page); return x && x.pageNumber ? x.pageNumber : null; };
  const pageNumbers = [];
  for (let page = 1; page <= Math.max(reference.pageCount || 0, target.pageCount || 0); page += 1) {
    const r = pnOf(reference, page); const t = pnOf(target, page);
    const rp = r ? r.printed : null; const tp = t ? t.printed : null;
    if (rp === null && tp === null) continue; // no PAGE field read on either side: nothing to compare
    const rec = { page, reference: rp, target: tp, ...(t && t.predicted !== undefined ? { targetPredicted: t.predicted } : {}), status: rp === null || tp === null ? 'NOT_MEASURED' : (rp === tp ? 'SAME' : 'DIFFERS') };
    if (rec.status === 'DIFFERS') rec.flags = ['PAGE_NUMBER_DIFFERS'];
    pageNumbers.push(rec);
  }
  // an element the reference text does not pair (TEXT_DIFFERS / NOT_IN_REFERENCE) has no fragment, but it is NOT nowhere: it sits BETWEEN its paired neighbours -- the search box a diff region on it is attributed to (open ends are named, never guessed)
  elements.forEach((e, i) => {
    if (e.status !== 'UNMAPPED' || (e.reason !== 'TEXT_DIFFERS' && e.reason !== 'NOT_IN_REFERENCE') || e.reference.fragments.length) return;
    let prev = null; for (let j = i - 1; j >= 0 && !prev; j -= 1) { const fs = elements[j].reference.fragments; if (fs.length) prev = fs[fs.length - 1]; }
    let next = null; for (let j = i + 1; j < elements.length && !next; j += 1) { const fs = elements[j].reference.fragments; if (fs.length) next = fs[0]; }
    const boxes = [];
    if (prev && next && prev.page === next.page) boxes.push({ page: prev.page, bboxPt: [Math.min(prev.bboxPt[0], next.bboxPt[0]), prev.bboxPt[3], Math.max(prev.bboxPt[2], next.bboxPt[2]), next.bboxPt[1]] });
    else { if (prev) boxes.push({ page: prev.page, bboxPt: [prev.bboxPt[0], prev.bboxPt[3], prev.bboxPt[2], OPEN] }); if (next) boxes.push({ page: next.page, bboxPt: [next.bboxPt[0], -OPEN, next.bboxPt[2], next.bboxPt[1]] }); }
    if (boxes.length) e.reference.searchBoxes = boxes.map(b => ({ page: b.page, bboxPt: b.bboxPt.map(r2), betweenNeighbours: true, openEnd: b.bboxPt.some(v => Math.abs(v) >= OPEN) }));
  });
  const leftovers = leftoverByPage((reference.unpairedRenderWords && reference.unpairedRenderWords.words) || [], elements, body, docxTables);
  const dys = elements.filter(e => e.wholeElementPair && e.deltaPt).map(e => e.deltaPt[0][1]);
  const pageOffset = dys.length ? { dyPt: r2(median(dys)), n: dys.length } : null;
  if (pageOffset) for (const e of elements) if (e.wholeElementPair && e.deltaPt && Math.abs(e.deltaPt[0][1] - pageOffset.dyPt) > th.outlierPt) e.flags.push('GEOMETRY_OUTLIER');
  const rp = reference.pageCount; const tp = target.pageCount;
  const pages = { reference: rp, target: tp, pageMap: 'IDENTITY', status: rp === tp ? 'SAME_COUNT' : 'COUNT_DIFFERS', unpairedReferencePages: rp > tp ? Array.from({ length: rp - tp }, (_v, i) => tp + i + 1) : [], unpairedTargetPages: tp > rp ? Array.from({ length: tp - rp }, (_v, i) => rp + i + 1) : [] };
  const count = (list, s) => list.filter(x => x.status === s).length;
  const stats = { elements: elements.length, MAPPED: count(elements, 'MAPPED'), NO_TEXT: count(elements, 'NO_TEXT'), AMBIGUOUS: count(elements, 'AMBIGUOUS'), PARTIAL: count(elements, 'PARTIAL'), UNMAPPED: count(elements, 'UNMAPPED'),
    pictures: { total: pictures.length, MAPPED: count(pictures, 'MAPPED'), UNMAPPED: count(pictures, 'UNMAPPED') }, drawings: { total: drawings.length, MAPPED: count(drawings, 'MAPPED'), UNMAPPED: count(drawings, 'UNMAPPED') }, furniture: { total: furniture.length, MAPPED: count(furniture, 'MAPPED') }, leftoverRegions: leftovers.regions.length };
  const core = { pages, pageOffset, elements, pictures, drawings, furniture, ...(pageNumbers.length ? { pageNumbers } : {}), leftovers };
  /** the identity of the MAP (idempotence): the same pair twice gives the same digest. The PDF sha256 of a render is NOT in it (the DS render carries a timestamp: two renders of the SAME bytes differ in it and in nothing else -- measured) */
  const mapDigest = crypto.createHash('sha256').update(JSON.stringify(core)).digest('hex');
  return { ok: true, unit: 'pt', frame: 'media', thresholdsEffective: th, ...core, stats, mapDigest,
    limits: ['SOURCE_COORDINATES_ARE_THE_REFERENCE_PDF_POINTS_TOP_LEFT_MEDIA_FRAME', 'POST_RENDER_COORDINATES_ARE_THE_RENDERED_INK_OF_THIS_ENGINE', 'THE_PAIRING_KEY_IS_THE_BODY_ELEMENT_IDENTITY_NOT_A_REGION_CUT_BY_GEOMETRY', 'BODY_INDEX_IS_VOLATILE_TOKEN_HASH_IS_STABLE_WHILE_THE_TEXT_IS', 'PAGE_PAIRING_IS_THE_IDENTITY', 'A_PARAGRAPH_HAS_NO_DOCX_SOURCE_COORDINATES', 'FURNITURE_IS_MAPPED_BY_PAGE_AND_PART_THE_REFERENCE_ANSWER_HAS_NO_BOX_FOR_IT', 'AN_UNPAIRED_ELEMENT_HAS_ONLY_A_BETWEEN_NEIGHBOURS_SEARCH_BOX'] };
}

/**
 * locateDiff(map, { page, bboxPt }) -- a visual-diff region (the #462 shape: the REFERENCE page, a box in PDF points) -> the objects it sits on, with the post-render place of each so the edit can be aimed at the target:
 * LOCATED | AMBIGUOUS_ACROSS (a second object takes >= `splitShare` of the first's overlap) | UNMAPPED:<reason> (the object under it is not mapped) | UNMAPPED:NO_OBJECT (blank paper) | FURNITURE_PAGE is not a region (furniture words are claimed, no box)
 */
function locateDiff(map, region, opts = {}) {
  const share = opts.splitShare === undefined ? map.thresholdsEffective.splitShare : opts.splitShare;
  const cands = [];
  for (const e of map.elements) e.reference.fragments.forEach((f, i) => { if (f.page === region.page) cands.push({ ref: `element:${e.index}`, rec: e, box: f.bboxPt, target: e.target.fragments[i] || null, ids: [e.id] }); });
  for (const e of map.elements) for (const sb of e.reference.searchBoxes || []) if (sb.page === region.page) cands.push({ ref: `element:${e.index}`, rec: e, box: sb.bboxPt, target: null, ids: [e.id], searchBox: true });
  for (const p of [...map.pictures, ...map.drawings]) if (p.reference.page === region.page && p.reference.bboxPt) cands.push({ ref: `${p.kind}:${p.element}:${p.docPr}`, rec: p, box: p.reference.bboxPt, target: p.target.page ? { page: p.target.page, bboxPt: p.target.bboxPt } : null, ids: [{ bodyIndex: p.element, kind: p.kind, docPr: p.docPr }] });
  const hits = cands.map(c => ({ c, a: inter(c.box, region.bboxPt) })).filter(h => h.a > 0).sort((x, y) => y.a - x.a || x.c.ref.localeCompare(y.c.ref));
  if (!hits.length) return { status: 'UNMAPPED:NO_OBJECT', reason: 'the diff region touches no reference object (blank paper, or a reference object the pairing did not claim)' };
  const top = hits[0]; const rivals = hits.slice(1).filter(h => h.a >= share * top.a && h.c.ref !== top.c.ref && !(h.c.rec === top.c.rec));
  const base = { object: top.c.ref, objects: top.c.ids, referenceBoxPt: top.c.box, target: top.c.target, flags: top.c.rec.flags || [], touches: hits.length, ...(top.c.searchBox ? { referenceBoxIs: 'BETWEEN_NEIGHBOURS_SEARCH_BOX' } : {}) };
  if (top.c.rec.status !== 'MAPPED') return { status: `UNMAPPED:${top.c.rec.reason || top.c.rec.status}`, ...base, ...(top.c.rec.firstMismatch ? { firstMismatch: top.c.rec.firstMismatch } : {}) };
  if (rivals.length) return { status: 'AMBIGUOUS_ACROSS', ...base, others: rivals.map(h => ({ object: h.c.ref, objects: h.c.ids })) };
  return { status: 'LOCATED', ...base };
}

module.exports = { mapReference, locateDiff, resolveThresholds, idOf, tokensOf, sha8, leftoverByPage, DEFAULTS, BOUNDS };
