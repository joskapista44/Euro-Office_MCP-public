'use strict';

/**
 * GH #457 U2 (design: docs/GH457-U0-DOCX-RENDERED-LINES-OVERFLOW-AND-PAGINATION-DRIFT-DESIGN-20261124.md sections 1, 2, 5): `docx_rendered_lines` -- the HANDLER. A SAVED docx (by Nextcloud fileId) is rendered through ROUTE_II ONCE (`acquirePdf`), the render is read IN-PROCESS on those PDF bytes by the landed #435 word boxes,
 * the #436 inventory handler and the #437 handler (the tables for the #452 pairing), the body elements are paired with it by the landed #456 core, and the three PURE cores of GH #457 U1 read what the issue asks for: the RENDERED LINES of every text element (src/server/docx-rendered-lines.cjs: where a line
 * breaks and WHY, the orphan / widow lines of a page split), the text that sits OUTSIDE its container (src/server/docx-render-overflow.cjs: text boxes; the table cells come from the #452 pairing) and the SOURCE of a pagination drift against a REFERENCE render (src/server/docx-render-drift.cjs).
 * READ-ONLY: the document is never edited and no PDF is written; the only write is an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud). NOT registered (U3).
 *
 * The geometry is the RENDERED INK of THIS engine at THIS render, in PDF points, top-left origin, y down, the page-media frame -- a line is the union of its word boxes, not the engine's line box. The WRITE half of the issue is GH #466, not this tool.
 * A drift answer against a PDF of ANOTHER producer is capped (`ONSET_ONLY`): its first own difference is evidence, every cause class is a candidate.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { resolveThresholds: resolveGeoThresholds } = require('./pdf-table-geometry.cjs');
const { tableGeometry, INLINE_MAX_BYTES } = require('./pdf-table-geometry-tool.cjs');
const { graphicsInventory } = require('./pdf-graphics-inventory-tool.cjs');
const { bodyOf, readFurniture, marginsOf } = require('./docx-body-structure.cjs');
const { docxTablesOf } = require('./docx-table-structure.cjs');
const { pairDocxTables, resolveThresholds: resolveTableThresholds } = require('./docx-table-render-geometry.cjs');
const { pairRendered, resolveThresholds: resolveObjectThresholds } = require('./docx-rendered-objects.cjs');
const { delegateTable, renderPagesOf, readWordPages, MAX_ELEMENT_SELECTION, UNPAIRED_WORDS_INLINE } = require('./docx-rendered-objects-tool.cjs');
const Lines = require('./docx-rendered-lines.cjs');
const Drift = require('./docx-render-drift.cjs');
const Overflow = require('./docx-render-overflow.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, createPdfReadCtx, brokerProblem, engineOf, pathProblem, listArg } = require('./pdf-read-common.cjs');

const KINDS = Object.freeze(['paragraph', 'table', 'sdt']);
const LAYERS = Object.freeze(['pairing', 'tables', 'geometry', 'lines', 'drift', 'overflow']);
const OWN_DIFFERENCES_INLINE = 40; // (start) how many own differences of a drift answer stay inline (the count is always whole)
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');
const r2 = v => Math.round(v * 100) / 100;

/** `thresholds` -> SIX named layers, each bounded by ITS owner (the layers are nested because two owners use the same key names: sizePt and containPt) */
function thresholdsArg(t) {
  if (t === undefined || t === null) t = {};
  if (!isObject(t)) return bad('thresholds must be an object');
  const top = objectProblem(t, 'thresholds', [...LAYERS]); if (top) return bad(top);
  const out = {};
  for (const [name, resolve] of [['pairing', resolveObjectThresholds], ['tables', resolveTableThresholds], ['geometry', resolveGeoThresholds], ['lines', Lines.resolveThresholds], ['drift', Drift.resolveThresholds], ['overflow', Overflow.resolveThresholds]]) {
    const layer = t[name]; if (layer !== undefined && !isObject(layer)) return bad(`thresholds.${name} must be an object`);
    const r = resolve(layer); if (!r.ok) return bad(`thresholds.${name}: ${r.reason}`);
    out[name] = r.thresholds;
  }
  out.geometryOverrides = isObject(t.geometry) ? t.geometry : {};
  return { ok: true, th: out };
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'kinds', 'elements', 'lines', 'overflow', 'reference', 'thresholds', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const kinds = listArg(args.kinds, 'kinds', KINDS.length, (k, i, a) => (!KINDS.includes(k) ? `kinds must be among ${KINDS.join(', ')}` : a.indexOf(k) !== i ? 'kinds must be unique' : null)); if (!kinds.ok) return kinds;
  const elements = listArg(args.elements, 'elements', MAX_ELEMENT_SELECTION, (n, i, a) => (!Number.isInteger(n) || n < 0 ? 'elements must be integers >= 0' : i > 0 && n <= a[i - 1] ? 'elements must be ascending and unique' : null)); if (!elements.ok) return elements;
  if (args.lines !== undefined && args.lines !== 'count' && args.lines !== 'full') return bad('lines must be "count" or "full"');
  if (args.overflow !== undefined && typeof args.overflow !== 'boolean') return bad('overflow must be a boolean');
  let reference = null;
  if (args.reference !== undefined) {
    const rp = objectProblem(args.reference, 'reference', ['fileId']); if (rp) return bad(rp);
    if (typeof args.reference.fileId !== 'string' || !FILE_ID.test(args.reference.fileId)) return bad('reference.fileId must be a numeric string');
    if (args.reference.fileId === args.fileId) return bad('reference.fileId must differ from fileId (a document compared with itself has no drift)');
    reference = { fileId: args.reference.fileId };
  }
  const th = thresholdsArg(args.thresholds); if (!th.ok) return th;
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, kinds: kinds.list, elements: elements.list, lines: args.lines || 'count', overflow: args.overflow === true, reference, th: th.th, target };
}

/**
 * ANALYSIS of ONE render (PURE): the #456 pairing of the body elements, the #452 pairing of the tables, the lines of every text element and their per-element metrics.
 * body / furniture / docxTables / margins = the package structure the render was made from, words = [{ words }], inv = the #436 inventory pages, tgPages = the #437 pages (null: no table pairing is needed)
 */
function analyze({ body, furniture, docxTables, margins, words, inv, tgPages, th }) {
  const { pages, unavailable } = renderPagesOf(words, inv);
  const core = pairRendered({ elements: body, furniture, pages, thresholds: th.pairing, margins });
  const t452 = tgPages ? pairDocxTables({ docxTables, renderPages: tgPages.map(p => ({ page: p.page, tables: p.tables || [], textColumns: p.textColumns || [] })), thresholds: th.tables }) : null;
  const lines = Lines.readAllLines({ elements: body, pairing: core, wordPages: pages, thresholds: th.lines });
  const metrics = Lines.elementMetrics({ elements: core.elements, lines, pictures: core.pictures, thresholds: th.lines });
  return { pages, unavailable, core, t452, lines, metrics };
}

/** the lines of one fragment, public shape (the word boxes stay inside) */
const publicLines = f => f.lines.map(l => ({ text: l.text, bboxPt: l.bboxPt, breakAfter: l.breakAfter }));
const unionBox = bs => [Math.min(...bs.map(b => b[0])), Math.min(...bs.map(b => b[1])), Math.max(...bs.map(b => b[2])), Math.max(...bs.map(b => b[3]))].map(r2);

/** one element of the answer: a text element carries its lines, a table the #452 pairing (pages, row splits, cell notes) */
function elementOf(el, an, v, tableOrd) {
  const flagUnavailable = x => (an.unavailable.length && (x.status === 'UNPAIRED' || x.status === 'PARTIAL') ? { ...x, flags: [...new Set([...(x.flags || []), 'RENDER_UNAVAILABLE'])] } : x);
  if (el.kind === 'table') {
    const tab = an.tableCountsAgree ? an.t452.tables[tableOrd] : null;
    if (!tab) return flagUnavailable({ index: el.index, kind: 'table', status: 'UNPAIRED', flags: ['TABLE_INDEX_UNRESOLVED'], confidence: { level: 'LOW', basis: ['the body reader and the table reader count a different number of top-level tables'] }, lineCount: null, fragments: [] });
    const d = delegateTable(an.core.elements[el.index], tab); // the PAIRED core element (it carries the flags and the fragments the #456 delegation reads), not the bare body element
    return flagUnavailable({ index: el.index, kind: 'table', status: d.status, flags: d.flags, confidence: d.confidence, lineCount: null, fragments: d.fragments.map(f => ({ page: f.page, bboxPt: f.bboxPt })), table: d.table,
      rowSplits: (tab.rows || []).filter(r => r.splitAcrossPages).map(r => ({ row: r.row, pages: r.pages })), ...(tab.cellNotes ? { cellNotes: tab.cellNotes } : {}) });
  }
  const pe = an.core.elements[el.index]; const rl = an.lines.get(el.index);
  const flags = [...new Set([...pe.flags, ...(rl ? rl.flags : [])])];
  return flagUnavailable({ index: el.index, kind: el.kind, status: pe.status, flags, confidence: pe.confidence, lineCount: rl ? rl.lineCount : 0,
    fragments: rl ? rl.fragments.map(f => ({ page: f.page, lineCount: f.lines.length, bboxPt: unionBox(f.lines.map(l => l.bboxPt)), ...(v.lines === 'full' ? { lines: publicLines(f) } : {}) })) : [], ...(rl && rl.hyphens.length ? { hyphens: rl.hyphens } : {}) });
}

/** the text boxes / shapes WITH text of the document, each judged against the rendered rectangle (the drawn path when there is one) */
function containersOf(body, an, v) {
  const out = [];
  for (const el of body) for (const d of el.drawings) {
    if ((d.kind !== 'textbox' && d.kind !== 'shape') || !d.text || typeof d.cx !== 'number' || typeof d.cy !== 'number') continue;
    const rep = Overflow.textBoxReport({ pages: an.pages, box: { paragraphs: [d.text], cxEmu: d.cx, cyEmu: d.cy, autofit: d.autofit ? 'shape' : 'none' }, thresholds: v.th.overflow });
    out.push({ element: el.index, docPr: d.docPr, kind: d.kind, declaredPt: [r2(d.cx / 12700), r2(d.cy / 12700)], ...rep });
  }
  return out;
}

const kindOf = el => el.kind;
/** the drift answer of the target against a reference analysis (PURE): the structural refusal is NAMED, never a partial comparison */
function driftOf({ v, body, tgt, ref, refKind, refSha, refPageCount, refBody }) {
  const sameShape = refKind !== 'docx' || (refBody.length === body.length && refBody.every((e, i) => kindOf(e) === kindOf(body[i])));
  if (!sameShape) return { status: 'REFERENCE_STRUCTURE_DIFFERS', referenceKind: refKind, referenceSha256: refSha, targetElements: body.length, referenceElements: refBody.length, reason: 'the reference document has another body structure (a different number or kind of elements): the elements cannot be compared one by one' };
  const c = Drift.compareRenders(ref.metrics, tgt.metrics, v.th.drift);
  const counts = c.per.reduce((a, p) => { a[p.cls] = (a[p.cls] || 0) + 1; return a; }, {});
  const unpaired = ref.core.elements.filter((e, i) => body[i].kind !== 'table' && (e.status === 'UNPAIRED' || e.status === 'AMBIGUOUS')).map(e => e.index);
  return { status: c.comparable === 0 ? 'NOTHING_COMPARABLE' : c.driftFree ? 'DRIFT_FREE' : 'DRIFT', referenceKind: refKind, referenceSha256: refSha, referencePageCount: refPageCount, comparable: c.comparable, driftFree: c.driftFree,
    firstOwnDifference: c.firstOwnDifference, firstShift: c.firstShift, firstPageDelta: c.firstPageDelta, lineLead: c.lineLead, causes: c.causes, classCounts: counts,
    ownDifferences: c.per.filter(p => p.cls === 'OWN_DIFFERENCE').map(p => ({ index: p.index, own: p.own })),
    ...(unpaired.length ? { referenceDoesNotPair: unpaired } : {}),
    confidenceCap: refKind === 'pdf' ? 'ONSET_ONLY' : 'SAME_ENGINE_SINGLE_PROPERTY_PAIRS_ONLY',
    limits: refKind === 'pdf' ? ['REFERENCE_PDF_MAY_BE_ANOTHER_PRODUCER: only the first own difference is evidence, every cause class is a candidate'] : [] };
}

/**
 * assemble({ v, src, body, furniture, docxTables, margins, tgt (analysis), ref (the reference analysis + its facts) | null, engine }) -> the contract result | a refusal. PURE: the validated request, the acquirePdf answer, the package structure and the analyses come in, plain objects go out.
 * The analysis runs on EVERY element; the selection (`kinds` / `elements`) only narrows what is reported.
 */
function assemble({ v, src, body, tgt, ref = null, engine }) {
  if (v.elements && v.elements[v.elements.length - 1] >= body.length) return bad(`the document has ${body.length} body element(s) (indexes 0..${Math.max(0, body.length - 1)}); elements names ${v.elements[v.elements.length - 1]}`);
  const an = { ...tgt, tableCountsAgree: !!tgt.t452 && tgt.t452.tables.length === body.filter(e => e.kind === 'table').length };
  let ord = 0; const all = body.map(el => { const e = elementOf(el, an, v, el.kind === 'table' ? ord : -1); if (el.kind === 'table') ord += 1; return e; });
  const keepEl = e => !v.elements || v.elements.includes(e); const keepKind = k => !v.kinds || v.kinds.includes(k);
  const unp = tgt.core.unpairedRenderWords;
  return {
    ok: true, fileId: v.fileId, sourceKind: 'docx', sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, ...(src.engine ? { renderEngine: src.engine } : {}), pageCount: src.pageCount, unit: 'pt', frame: 'media',
    thresholdsEffective: { pairing: v.th.pairing, tables: v.th.tables, geometry: v.th.geometry, lines: v.th.lines, drift: v.th.drift, overflow: v.th.overflow }, engine, bodyElementCount: body.length, renderUnavailablePages: tgt.unavailable,
    elements: all.filter(e => keepEl(e.index) && keepKind(e.kind)),
    ...(v.overflow ? { containers: containersOf(body, an, v).filter(c => keepEl(c.element)) } : {}),
    ...(ref ? { drift: driftOf({ v, body, tgt, ...ref }) } : {}),
    unpairedRenderWords: { count: unp.length, words: unp },
    limits: ['POSITIONS_ARE_THE_RENDERED_INK_OF_THIS_ENGINE_NOT_THE_LINE_BOX', 'A_LINE_IS_THE_UNION_OF_ITS_WORD_BOXES', 'EVIDENCE_IS_NAMED_PER_ITEM_NEVER_A_GUESSED_LINE_OR_CAUSE', 'THE_WRITE_HALF_OF_THE_ISSUE_IS_GH_466', ...(v.overflow ? ['CONTAINERS_ARE_TEXT_BOXES_AND_SHAPES_WITH_TEXT_TABLE_CELLS_COME_FROM_THE_TABLE_PAIRING'] : [])],
  };
}

/** the answer that stays inline when the full result went to `target.path` */
const reducedEl = e => ({ index: e.index, kind: e.kind, status: e.status, confidence: e.confidence, flags: e.flags, lineCount: e.lineCount, pages: e.fragments.map(f => f.page), ...(e.table ? { table: e.table } : {}) });
const inlineOf = r => ({ ...r, elements: r.elements.map(reducedEl), unpairedRenderWords: { count: r.unpairedRenderWords.count, words: r.unpairedRenderWords.words.slice(0, UNPAIRED_WORDS_INLINE) },
  ...(r.drift && r.drift.ownDifferences ? { drift: { ...r.drift, ownDifferences: r.drift.ownDifferences.slice(0, OWN_DIFFERENCES_INLINE) } } : {}) });

/** the render read of ONE acquired source (the landed handlers read the PDF bytes acquirePdf already produced: no second source read, no second render; THIS handler owns the inline cap) */
async function readRender(ctx, v, fileId, src, withTables) {
  const renderCtx = { ...ctx, ncSource: { readPackage: async () => ({ ok: true, bytes: src.bytes }) }, limits: { ...ctx.limits, inlineMaxBytes: Number.MAX_SAFE_INTEGER, includePatternImages: true } };
  const ww = await readWordPages(ctx, src.bytes, src.pageCount); if (!ww.ok) return ww;
  const inv = await graphicsInventory(renderCtx, { fileId, box: 'media' }); if (!inv.ok) return inv;
  let tg = null;
  if (withTables) { tg = await tableGeometry(renderCtx, { fileId, box: 'media', ...(Object.keys(v.th.geometryOverrides).length ? { thresholds: v.th.geometryOverrides } : {}) }); if (!tg.ok) return tg; }
  return { ok: true, words: ww.pages, inv: inv.pages, tg, engine: { ...(tg ? tg.engine : {}), pdftotext: await engineOf(ctx.poppler, 'pdftotext'), ...(inv.engine && inv.engine.pdfimages ? { pdfimages: inv.engine.pdfimages } : {}) } };
}

async function docxRenderedLines(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  if (src.sourceKind !== 'docx') return refuse('VALIDATE', 'SOURCE_NOT_DOCX', 'the fileId points at a PDF: there is no DOCX body to read lines for; pdf_page_geometry reads a PDF');
  const body = bodyOf(src.sourceBytes); const docxTables = docxTablesOf(src.sourceBytes);
  if (!body || !docxTables) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', 'word/document.xml is missing or not a balanced body structure; nothing is read partially');
  const limit = checkPageLimit(src.pageCount, null, ctx.limits.maxPages); if (limit) return limit;
  const furniture = readFurniture(src.sourceBytes); const margins = marginsOf(src.sourceBytes);
  const rd = await readRender(ctx, v, v.fileId, src, true); if (!rd.ok) return rd;
  const tgt = analyze({ body, furniture, docxTables, margins, words: rd.words, inv: rd.inv, tgPages: rd.tg.pages, th: v.th });

  let ref = null;
  if (v.reference) {
    const rs = await acquirePdf(ctx, v.reference.fileId);
    if (!rs.ok) return { ...rs, reason: `reference: ${rs.reason || rs.code}` };
    const rlimit = checkPageLimit(rs.pageCount, null, ctx.limits.maxPages); if (rlimit) return rlimit;
    const rr = await readRender(ctx, v, v.reference.fileId, rs, false); if (!rr.ok) return rr;
    let refBody = body; let refFurniture = furniture; let refMargins = margins;
    if (rs.sourceKind === 'docx') {
      refBody = bodyOf(rs.sourceBytes); if (!refBody) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', 'the reference docx has no readable body structure; nothing is read partially');
      refFurniture = readFurniture(rs.sourceBytes); refMargins = marginsOf(rs.sourceBytes);
    }
    const compare = refBody.length === body.length || rs.sourceKind !== 'docx';
    ref = { ref: compare ? analyze({ body: refBody, furniture: refFurniture, docxTables: [], margins: refMargins, words: rr.words, inv: rr.inv, tgPages: null, th: v.th }) : null, refKind: rs.sourceKind, refSha: rs.sourceKind === 'docx' ? rs.sourceSha256 : rs.pdfSha256, refPageCount: rs.pageCount, refBody };
  }
  const result = assemble({ v, src, body, tgt, ref, engine: rd.engine });
  if (!result.ok) return result;
  const inlineCap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) {
    const shown = { ...result, unpairedRenderWords: { count: result.unpairedRenderWords.count, words: result.unpairedRenderWords.words.slice(0, UNPAIRED_WORDS_INLINE) } };
    const size = Buffer.byteLength(JSON.stringify(shown));
    return size > inlineCap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${inlineCap}; pass target.path (a new local .json file) to receive the full result`, { size }) : shown;
  }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...inlineOf(result), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a SAVED docx (a PDF is refused: there is no DOCX body to read lines for)' },
    kinds: { type: 'array', minItems: 1, maxItems: KINDS.length, items: { enum: [...KINDS] }, description: 'Optional filter of what is REPORTED (paragraph | table | sdt); default all. The analysis always runs on the whole body' },
    elements: { type: 'array', minItems: 1, maxItems: MAX_ELEMENT_SELECTION, items: { type: 'integer', minimum: 0 }, description: 'Optional 0-based body-child indexes (the docx_read order), ascending and unique; default all' },
    lines: { enum: ['count', 'full'], description: '"count" (default): the line COUNT and box per page fragment; "full": every rendered line (text, box, where and why it breaks)' },
    overflow: { type: 'boolean', description: 'Also report the text boxes / shapes with text whose text sits OUTSIDE the drawn box (below it, across its edge, a token broken by characters, words missing from the text layer); default false' },
    reference: { type: 'object', properties: { fileId: { type: 'string', pattern: FILE_ID.source } }, required: ['fileId'], additionalProperties: false, description: 'Optional: a SAVED docx (rendered the same way) or a PDF (any producer) to compare AGAINST -- the first element that differs BY ITSELF vs the first that merely SHIFTED, the cause class with evidence and scope. A PDF of another producer caps the answer at its onset' },
    thresholds: { type: 'object', description: 'Optional bounded overrides in six layers: pairing (sizePt, containPt, arrowPt), tables (columnTolPt, regionTolPt), geometry (the #437 table detection), lines (lineOverlap, containPt, minPitchPt), drift (ratioTol, yTolPt, xTolPt, pitchTol, globalShare), overflow (sizePt, insetMaxPt, ascentPt, edgePt, xBandPt); the effective values are always echoed' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createDocxRenderedLinesTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createDocxRenderedLinesTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'READ-ONLY: for a SAVED docx (by Nextcloud fileId) report the RENDERED LINES of every paragraph (text, box in PDF points, and where and why each line breaks: between words, after a hyphen, a word broken by characters, a page end), the page split of a paragraph (ORPHAN_LINE / WIDOW_LINE) and of a table (row splits, through the docx_table_render_geometry pairing), '
      + 'optionally the text that sits OUTSIDE its container (text boxes and shapes: below the box, across its edge, a token broken by characters, words missing from the text layer; table cells: text drawn outside an exact-height row), and optionally the SOURCE of a pagination drift against a reference render (the first element that differs by ITSELF vs the first that merely shifted, the cause class -- font width, paragraph spacing, line pitch, picture height, left edge, top of page -- with evidence and scope). '
      + 'The geometry is the RENDERED INK of THIS engine at THIS render, not the line box and not a property of the document; an unsaved editor state is invisible; an element that cannot be read gets its status and evidence, never a guessed line or a guessed cause. A drift against a PDF of another producer is capped at its onset. '
      + 'The document is never edited; writes only an optional NEW local .json.',
    inputSchema: INPUT_SCHEMA,
    handler: args => docxRenderedLines(ctx, args),
  };
}

module.exports = { createDocxRenderedLinesTool, docxRenderedLines, validateRequest, analyze, assemble, driftOf, KINDS, LAYERS };
