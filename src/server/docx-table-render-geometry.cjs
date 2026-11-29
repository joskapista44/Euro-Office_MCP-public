'use strict';

/**
 * GH #452 U1 (design: docs/GH452-U0-DOCX-TABLE-RENDER-GEOMETRY-DESIGN-20261124.md sections 2, 3, 5): the PURE core of `docx_table_render_geometry` -- the PAIRING of the DOCX tables (src/server/docx-table-structure.cjs) with the tables of a RENDER of the same document
 * (the #437 `pdf_table_geometry` pages: tables, cells with their boxes / words / text-line counts, span, parentCell). NO process is spawned and nothing is read from disk or the network: arrays come in, plain objects go out.
 *
 * MEASURED facts this code stands on:
 *   U0c (SYNTHETIC renders, the generator's own page breaks): a spill is TWO render tables; a repeated header row is recognised by equality with the DOCX header row and is not a DOCX row; a split row is two fragments whose texts CONCATENATE to the DOCX row; identical tables are paired by ORDER only;
 *   the holder cell's text includes its nested words; a render table with no DOCX table and the reverse are named, never forced.
 *   U0d (the REAL Euro Office / DS render, 6 pages, capture 2026-11-24): the repeated header IS drawn on the continuation page (recognised); a row that may NOT split (`cantSplit`) WAS split across two pages anyway -> `CANT_SPLIT_NOT_HONOURED`; a NESTED table is NOT a separate render table: the #437 core
 *   reads the holder and the nested table as ONE refined grid (`NESTED_OR_REFINED_GRID`, no parentCell) -> the holder is paired through the coarsened grid, the nested table is named UNAVAILABLE (`NESTED_RENDERED_AS_REFINED_GRID`); and ONE text difference must not unpair every later table -> RESYNC (a table looks AHEAD for the first render table that starts like it).
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)`; they are ALWAYS echoed and overridable within BOUNDS -- never silently. The geometry is the RENDERED layout of THIS engine at THIS render, not a property of the document.
 */

const crypto = require('node:crypto');
const { norm, fullText, gridCells, headerRowCount } = require('./docx-table-structure.cjs');

const DEFAULT_THRESHOLDS = Object.freeze({
  columnTolPt: 1.0,   // (start) the column boundaries of two pieces of ONE table agree within this
  regionTolPt: 1.5,   // (start) a refined-grid cell belongs to a holder's x-range within this of the holder's neighbours' edges
});
const BOUNDS = Object.freeze({ columnTolPt: [0.1, 10], regionTolPt: [0.1, 10] });
/** { ok, thresholds } | { ok:false, reason } -- an unknown key, a non-number or an out-of-bounds value is a refusal (BAD_REQUEST upstream), never clamped */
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
const near = (a, b, t) => Math.abs(a - b) <= t;
const cellText = c => norm(c.words.map(w => w.text).join(' '));
const cellIdx = (row, gc) => { const c = row.cells.find(x => x.gridCol === gc && x.vMerge !== 'continue'); return c ? c.cell : -1; };
const unionBox = bs => [Math.min(...bs.map(b => b[0])), Math.min(...bs.map(b => b[1])), Math.max(...bs.map(b => b[2])), Math.max(...bs.map(b => b[3]))];

/** the render table's rows as the grid sees them: the cells that START in each row, left to right */
function renderRows(t) {
  const by = new Map(); for (const c of t.cells) { if (!by.has(c.r0)) by.set(c.r0, []); by.get(c.r0).push(c); }
  return [...by.entries()].sort((a, b) => a[0] - b[0]).map(([r, cells]) => ({ r, cells: cells.sort((a, b) => a.c0 - b.c0) }));
}
/**
 * GH #457 U1c: a DOCX cell text against the words of a render cell, token by token. Beyond the plain equality it tolerates what the REAL engine measurably does (the GH #457 U0d re-capture, 2026-11-24):
 *   a word WIDER than its column is broken BY CHARACTERS over several lines -> the render has `Donaud ampfsc hifffahrt sgesell schaft` for `Donaudampfschifffahrtsgesellschaft`; each DOCX token must equal the concatenation of 1..12 CONSECUTIVE render words, EXACTLY (CELL_TOKEN_SPLIT_ACROSS_LINES);
 *   a row of EXACT height does not clip: the words that do not fit are drawn BELOW the row, outside the drawn cell, so the render cell holds only a PREFIX of the DOCX cell's tokens (CELL_TEXT_OUTSIDE_EXACT_ROW) -- accepted ONLY for a row declared `hRule="exact"`, and only as a prefix (at least one token inside).
 * -> { ok, split?, outside? } -- everything else is the plain equality, unchanged.
 */
function matchTokens(dt, rt, prefix) {
  let j = 0; let split = false;
  for (let i = 0; i < dt.length; i += 1) {
    if (j >= rt.length) return prefix && i >= 1 ? { ok: true, split, outside: dt.length - i } : { ok: false };
    let acc = ''; let q = 0; let hit = false;
    for (; q < 12 && j + q < rt.length; q += 1) { acc += rt[j + q]; if (acc === dt[i]) { hit = true; break; } if (!dt[i].startsWith(acc)) break; }
    if (!hit) return { ok: false }; if (q > 0) split = true; j += q + 1;
  }
  return j === rt.length ? { ok: true, split } : { ok: false };
}
const tokensOf = s => (s ? s.split(' ') : []);
function cellEq(dc, rc, exact) {
  const d = fullText(dc); const r = cellText(rc); if (d === r) return { ok: true };
  const full = matchTokens(tokensOf(d), tokensOf(r), false); if (full.ok) return full;
  return exact ? matchTokens(tokensOf(d), tokensOf(r), true) : { ok: false };
}
/** a DOCX grid row equals a render row: the same cell count, each cell's text (see cellEq), gridSpan = colSpan, gridCol = c0 */
const rowEq = (dr, pr) => { const d = gridCells(dr); return d.length === pr.cells.length && d.every((c, i) => c.gridSpan === pr.cells[i].colSpan && c.gridCol === pr.cells[i].c0 && cellEq(c, pr.cells[i], !!dr.exactHeight).ok); };
/** the notes a row match carries: which cells were matched through a character split / a text drawn outside an exact-height row */
const rowNotes = (dr, pr) => gridCells(dr).map((c, i) => ({ cell: c.cell, ...cellEq(c, pr.cells[i], !!dr.exactHeight) })).filter(x => x.split || x.outside);
/** the texts only (a refined grid changes the spans and the columns, not the order of the outer cells' texts) */
const rowTextEq = (dr, pr) => { const d = gridCells(dr).filter(c => !c.nested.length); const p = pr.cells.filter(c => c.words.length); return d.length > 0 && d.every(c => p.some(x => cellText(x) === fullText(c))); };
const concatEq = (dr, a, b) => { const d = gridCells(dr); return d.length === a.cells.length && d.length === b.cells.length && d.every((c, i) => fullText(c) === norm(`${cellText(a.cells[i])} ${cellText(b.cells[i])}`) || matchTokens(tokensOf(fullText(c)), [...tokensOf(cellText(a.cells[i])), ...tokensOf(cellText(b.cells[i]))], false).ok); };

/**
 * the refined grid (a render table flagged NESTED_OR_REFINED_GRID) coarsened to the DOCX's own rows and cells: the render rows linked by a cell that spans them are ONE DOCX row; a plain DOCX cell is the render cell with the same text, left to right; a HOLDER cell is
 * what lies between its neighbours and must read, row-major, as the holder's text (own paragraphs + nested words). -> { ok, rows:[{ row, cells:[{ row, cell, bboxPt, lines, holder }] , renderRows }], reason } -- all or nothing.
 */
function coarsen(dt, piece, th) {
  const t = piece.t; const n = t.rows; const parent = Array.from({ length: n }, (_v, i) => i); const find = i => { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
  for (const c of t.cells) for (let k = 1; k < c.rowSpan; k += 1) parent[find(c.r0 + k)] = find(c.r0);
  const groups = new Map(); for (let r = 0; r < n; r += 1) { const g = find(r); if (!groups.has(g)) groups.set(g, []); groups.get(g).push(r); }
  const order = [...groups.values()].sort((a, b) => a[0] - b[0]);
  if (order.length !== dt.rows.length) return { ok: false, reason: `the refined grid coarsens to ${order.length} rows, the DOCX table has ${dt.rows.length}` };
  const out = []; const used = new Set();
  for (let i = 0; i < dt.rows.length; i += 1) {
    const cells = t.cells.filter(c => order[i].includes(c.r0)).sort((a, b) => a.bboxPt[0] - b.bboxPt[0] || a.bboxPt[1] - b.bboxPt[1]); const dcs = gridCells(dt.rows[i]); const placed = []; let from = 0;
    const slots = dcs.map(dc => {
      if (dc.nested.length) return { dc, holder: true };
      const idx = cells.findIndex((c, k) => k >= from && !used.has(c.id) && cellEq(dc, c, false).ok); if (idx < 0) return { dc, miss: true };
      from = idx + 1; used.add(cells[idx].id); return { dc, cell: cells[idx] };
    });
    if (slots.some(s => s.miss)) return { ok: false, reason: `DOCX row ${i}: a cell's text is not in the refined grid` };
    const x0 = Math.min(...t.cells.map(c => c.bboxPt[0])); const x1 = Math.max(...t.cells.map(c => c.bboxPt[2])); const y0 = Math.min(...cells.map(c => c.bboxPt[1])); const y1 = Math.max(...cells.map(c => c.bboxPt[3]));
    const rowOut = { row: i, cells: [] };
    slots.forEach((s, k) => {
      if (!s.holder) { rowOut.cells.push({ row: i, cell: s.dc.cell, bboxPt: s.cell.bboxPt, lines: s.cell.textLines, holder: false, gridCol: s.dc.gridCol, gridSpan: s.dc.gridSpan, rowSpan: s.cell.rowSpan }); return; }
      let left = x0; for (let j = k - 1; j >= 0; j -= 1) if (slots[j].cell) { left = slots[j].cell.bboxPt[2]; break; }
      let right = x1; for (let j = k + 1; j < slots.length; j += 1) if (slots[j].cell) { right = slots[j].cell.bboxPt[0]; break; }
      const inside = cells.filter(c => !used.has(c.id) && c.bboxPt[0] >= left - th.regionTolPt && c.bboxPt[2] <= right + th.regionTolPt);
      const text = norm(inside.sort((a, b) => a.bboxPt[1] - b.bboxPt[1] || a.bboxPt[0] - b.bboxPt[0]).map(cellText).filter(Boolean).join(' '));
      if (text !== fullText(s.dc)) { rowOut.fail = `DOCX row ${i}: the holder cell reads "${text}" in the refined grid, expected "${fullText(s.dc)}"`; return; }
      inside.forEach(c => used.add(c.id)); placed.push(s);
      const rowsOf = new Map(); for (const c of inside) rowsOf.set(c.r0, Math.max(rowsOf.get(c.r0) || 0, c.textLines)); const box = unionBox(inside.map(c => c.bboxPt));
      rowOut.cells.push({ row: i, cell: s.dc.cell, bboxPt: [left, y0, right, y1].map(r2), lines: [...rowsOf.values()].reduce((a, b) => a + b, 0), holder: true, gridCol: s.dc.gridCol, gridSpan: s.dc.gridSpan, rowSpan: 1, innerBoxPt: box.map(r2) });
    });
    if (rowOut.fail) return { ok: false, reason: rowOut.fail };
    out.push(rowOut);
  }
  return { ok: true, rows: out };
}

/** the nested DOCX tables of a PAIRED outer table, paired with the render tables whose `parentCell` is the holder's rendered cell (a render that draws the nested grid as its OWN table); one level, a deeper nesting is named */
function pairNested(dt, res, allRender) {
  const out = [];
  dt.rows.forEach((r, ri) => r.cells.forEach(c => c.nested.forEach((nt, ni) => {
    const hold = res.cells.find(x => x.row === ri && x.cell === c.cell); const cands = allRender.filter(x => x.t.parentCell && hold && hold.cellId && x.t.parentCell.cell === hold.cellId); const piece = cands[ni];
    const deeper = nt.rows.some(rr => rr.cells.some(cc => cc.nested.length));
    if (!piece) { out.push({ holder: { row: ri, cell: c.cell }, nestedIndex: ni, status: 'UNPAIRED', code: 'NESTED_NOT_RENDERED_AS_A_TABLE' }); return; }
    const rows = renderRows(piece.t); const ok = nt.rows.length === rows.length && nt.rows.every((row, k) => rowEq(row, rows[k]));
    if (!ok) { out.push({ holder: { row: ri, cell: c.cell }, nestedIndex: ni, status: 'UNPAIRED', code: 'TEXT_MISMATCH', renderTable: piece.t.id }); return; }
    out.push({ holder: { row: ri, cell: c.cell }, nestedIndex: ni, status: 'PAIRED', renderTable: piece.t.id, ...(deeper ? { flags: ['NESTED_DEPTH_NOT_PAIRED'] } : {}),
      cells: rows.flatMap((rw, k) => rw.cells.map(x => ({ row: k, cell: cellIdx(nt.rows[k], x.c0), fragments: [{ page: piece.page, bboxPt: x.bboxPt.map(r2), lines: x.textLines }] }))) });
  })));
  return out;
}

/**
 * THE PAIRING. docxTables = readDocxTables(...) (body order); renderPages = [{ page, tables: [#437 table...], textColumns? }] (reading order). -> { tables:[...contract shape...], unpairedRenderTables:[{ id, page, bboxPt, rows, cols }], renderPieceCount }.
 * Sequential in body order with RESYNC; a repeated header, a split row, a refined nested grid and duplicate signatures are handled as named in the file header. Nothing is guessed: a table that stops names its FIRST MISMATCH.
 */
function pairDocxTables({ docxTables, renderPages, thresholds = DEFAULT_THRESHOLDS }) {
  const th = thresholds;
  const pieces = renderPages.flatMap(p => p.tables.filter(t => !t.parentCell).map(t => ({ page: p.page, t, rows: renderRows(t) })));
  const sig = t => t.rows.map(r => gridCells(r).map(c => fullText(c)).join('\u0001')).join('\u0002');
  const dup = docxTables.map(t => docxTables.filter(o => sig(o) === sig(t)).length > 1);
  const used = new Set(); let cursor = 0; const out = [];
  const anyTextColumns = renderPages.some(p => (p.textColumns || []).length > 0);

  for (const dt of docxTables) {
    const hdr = headerRowCount(dt);
    const res = { index: dt.index, status: 'UNPAIRED', pieces: [], cells: [], flags: [], nested: [], rowSplits: [], cellNotes: [], _dup: dup[dt.index] };
    const startsLike = pc => !!pc && pc.rows.length > 0 && dt.rows.length > 0 && (rowEq(dt.rows[0], pc.rows[0]) || ((pc.t.flags || []).includes('NESTED_OR_REFINED_GRID') && rowTextEq(dt.rows[0], pc.rows[0])));
    if (cursor < pieces.length && !startsLike(pieces[cursor])) { let j = cursor + 1; while (j < pieces.length && !startsLike(pieces[j])) j += 1; if (j < pieces.length) { res.flags.push('RENDER_TABLES_SKIPPED_BEFORE'); res.skippedRenderTables = j - cursor; cursor = j; } }
    let d = 0;
    while (d < dt.rows.length && cursor < pieces.length) {
      const pc = pieces[cursor]; let rows = pc.rows; let repeated = 0;
      if (res.pieces.length && hdr && d >= hdr) { let k = 0; while (k < hdr && rows[k] && rowEq(dt.rows[k], rows[k])) k += 1; if (k === hdr) { repeated = hdr; rows = rows.slice(hdr); } }
      const rec = { page: pc.page, tableId: pc.t.id, rows: [], repeatedHeaderRows: repeated }; let ok = true; let split = null;
      if (res.pieces.length === 0 && d === 0 && !rowEq(dt.rows[0], rows[0]) && (pc.t.flags || []).includes('NESTED_OR_REFINED_GRID')) {
        const co = coarsen(dt, pc, th);
        if (co.ok) {
          for (const r of co.rows) { rec.rows.push(r.row); for (const c of r.cells) res.cells.push({ row: r.row, cell: c.cell, cellId: null, gridCol: c.gridCol, gridSpan: c.gridSpan, rowSpan: c.rowSpan, holder: c.holder, frags: [{ page: pc.page, bbox: c.bboxPt, lines: c.lines }] }); }
          d = dt.rows.length; res.pieces.push(rec); used.add(cursor); cursor += 1; res.flags.push('NESTED_RENDERED_AS_REFINED_GRID');
          for (const r of dt.rows) for (const c of r.cells) c.nested.forEach((_n, ni) => res.nested.push({ holder: { row: dt.rows.indexOf(r), cell: c.cell }, nestedIndex: ni, status: 'UNAVAILABLE', code: 'NESTED_RENDERED_AS_REFINED_GRID', renderTable: pc.t.id }));
          break;
        }
        res.coarsenFailure = co.reason;
      }
      for (let k = 0; k < rows.length && d < dt.rows.length; k += 1) {
        if (rowEq(dt.rows[d], rows[k])) { for (const n of rowNotes(dt.rows[d], rows[k])) { if (n.split) res.flags.push('CELL_TOKEN_SPLIT_ACROSS_LINES'); if (n.outside) { res.flags.push('CELL_TEXT_OUTSIDE_EXACT_ROW'); res.cellNotes.push({ row: d, cell: n.cell, tokensOutside: n.outside }); } } rec.rows.push(d); for (const c of rows[k].cells) res.cells.push({ row: d, cell: cellIdx(dt.rows[d], c.c0), cellId: c.id, gridCol: c.c0, gridSpan: c.colSpan, rowSpan: c.rowSpan, holder: false, frags: [{ page: pc.page, bbox: c.bboxPt, lines: c.textLines }] }); d += 1; continue; }
        const nx = pieces[cursor + 1];
        if (k === rows.length - 1 && nx && nx.rows.length && concatEq(dt.rows[d], rows[k], nx.rows[0])) { split = { row: d }; for (const c of rows[k].cells) res.cells.push({ row: d, cell: cellIdx(dt.rows[d], c.c0), cellId: c.id, gridCol: c.c0, gridSpan: c.colSpan, rowSpan: c.rowSpan, holder: false, frags: [{ page: pc.page, bbox: c.bboxPt, lines: c.textLines }] }); break; }
        ok = false; res.firstMismatch = { docxRow: d, docxCells: gridCells(dt.rows[d]).map(c => fullText(c)), renderRow: rows[k].cells.map(cellText), renderPiece: pc.t.id, page: pc.page, pieceRow: k }; break;
      }
      if (rec.rows.length || split) { res.pieces.push(rec); used.add(cursor); }
      if (!ok) break;
      cursor += 1;
      if (split) {
        const nx = pieces[cursor]; for (const c of nx.rows[0].cells) { const cc = res.cells.find(x => x.row === split.row && x.cell === cellIdx(dt.rows[split.row], c.c0)); if (cc) cc.frags.push({ page: nx.page, bbox: c.bboxPt, lines: c.textLines }); }
        res.rowSplits.push({ row: split.row, pages: [pc.page, nx.page] }); res.flags.push('ROW_SPLIT_ACROSS_PAGES'); if (dt.rows[split.row].cantSplit) res.flags.push('CANT_SPLIT_NOT_HONOURED');
        d += 1; res.pieces.push({ page: nx.page, tableId: nx.t.id, rows: [split.row], repeatedHeaderRows: 0, continuationOfRow: split.row }); used.add(cursor);
        nx.rows = nx.rows.slice(1); if (!nx.rows.length) cursor += 1;
      }
    }
    if (d === dt.rows.length) res.status = res.pieces.length > 1 ? 'PAIRED_SPILLS' : 'PAIRED';
    else {
      res.status = d ? 'PARTIAL' : 'UNPAIRED'; if (d && cursor < pieces.length) cursor += 1;
      // GH #457 U1c: a table whose FIRST row mismatched its candidate leaves the cursor on that piece, so the NEXT unpaired table named the SAME piece as its mismatch (a misattribution). The piece is passed over -- only while enough render tables remain
      // for the DOCX tables still to come (a 1:1 reading is still possible); otherwise nothing is guessed and the cursor stays.
      if (!d && res.firstMismatch && cursor < pieces.length && pieces.length - (cursor + 1) >= docxTables.length - dt.index - 1) cursor += 1;
    }
    out.push(res);
  }
  const unpairedRender = pieces.map((p, i) => ({ p, i })).filter(({ p, i }) => !used.has(i) && p.rows.length).map(({ p }) => ({ id: p.t.id, page: p.page, bboxPt: p.t.bboxPt, rows: p.t.rows, cols: p.t.cols }));
  const allRender = renderPages.flatMap(p => p.tables.map(t => ({ page: p.page, t })));
  for (const res of out) if ((res.status === 'PAIRED' || res.status === 'PAIRED_SPILLS') && !res.nested.length) res.nested = pairNested(docxTables[res.index], res, allRender);
  // a DOCX table that stops while NO unused render table is left lost its render (nothing remains to mismatch with); with unused render tables left, its text differs from one of them
  const renderMissing = unpairedRender.length === 0 && out.some(t => t.status === 'UNPAIRED');
  const tables = out.map(res => finish(res, docxTables[res.index], pieces, { th, renderMissing, noCandidate: unpairedRender.length === 0, anyTextColumns, hdr: headerRowCount(docxTables[res.index]) }));
  return { tables, unpairedRenderTables: unpairedRender, renderPieceCount: pieces.length };
}

/** completes ONE table's result: the flags that need the whole picture, the contract shape, the confidence */
function finish(res, dt, pieces, { th, renderMissing, noCandidate, anyTextColumns, hdr }) {
  const flags = [...res.flags]; let status = res.status;
  if (status === 'PARTIAL' || (status === 'UNPAIRED' && !noCandidate)) flags.push('TEXT_MISMATCH');
  if (status === 'UNPAIRED' && noCandidate) { flags.push('NOT_RENDERED'); delete res.firstMismatch; if (anyTextColumns) flags.push('BORDERLESS_RENDER_POSSIBLE'); }
  if (res._dup && (status === 'PAIRED' || status === 'PAIRED_SPILLS')) { if (!renderMissing) flags.push('ORDER_ONLY'); else { flags.push('ORDER_ONLY', 'RENDER_COUNT_MISMATCH'); status = 'AMBIGUOUS'; } }
  const pcs = res.pieces.map(p => pieces.find(x => x.t.id === p.tableId));
  if (res.pieces.length > 1) {
    const base = pcs[0] && pcs[0].t.colBoundaries ? pcs[0].t.colBoundaries.map(b => b.ptX) : null;
    if (base && pcs.slice(1).some(p => p && p.t.colBoundaries && (p.t.colBoundaries.length !== base.length || p.t.colBoundaries.some((b, i) => !near(b.ptX, base[i], th.columnTolPt))))) flags.push('COLUMN_BOUNDARIES_DIFFER_ACROSS_PIECES');
    for (let i = 0; i + 1 < res.pieces.length; i += 1) { const last = res.pieces[i].rows[res.pieces[i].rows.length - 1]; const next = res.pieces[i + 1].continuationOfRow !== undefined ? null : res.pieces[i + 1].rows[0]; if (next !== null && next !== undefined && next < dt.rows.length && dt.rows[next].cells.some(c => c.vMerge === 'continue') && last !== undefined) { flags.push('VMERGE_ACROSS_PAGES_POSSIBLE'); break; } }
  }
  const cells = res.cells.map(c => ({ row: c.row, cell: c.cell, gridCol: c.gridCol, gridSpan: c.gridSpan, rowSpan: c.rowSpan, text: (() => { const dc = dt.rows[c.row].cells.find(x => x.cell === c.cell); return dc ? dc.text : null; })(), ...(c.holder ? { holder: true } : {}), fragments: c.frags.map(f => ({ page: f.page, bboxPt: f.bbox.map(r2), lines: f.lines })), flags: c.frags.length > 1 ? ['SPLIT_ACROSS_PAGES'] : [] }));
  const rowsOut = dt.rows.map((r, i) => ({ row: i, header: !!r.header, cantSplit: !!r.cantSplit, pages: [...new Set(cells.filter(c => c.row === i).flatMap(c => c.fragments.map(f => f.page)))].sort((a, b) => a - b), splitAcrossPages: res.rowSplits.some(s => s.row === i) }));
  const out = {
    index: res.index, key: crypto.createHash('sha256').update([res.index, dt.rows.map(r => gridCells(r).map(c => fullText(c)).join('\u0001')).join('\u0002'), res.pieces.map(p => `${p.page}:${p.tableId}:${p.rows.join(',')}`).join(';')].join('|')).digest('hex').slice(0, 12),
    status, flags: [...new Set(flags)], docx: { rows: dt.rows.length, gridCols: Math.max(0, ...dt.rows.map(r => gridCells(r).reduce((a, c) => a + c.gridSpan, 0))), headerRows: hdr, nestedTables: dt.rows.reduce((a, r) => a + r.cells.reduce((b, c) => b + c.nested.length, 0), 0) },
    pieces: res.pieces.map(p => ({ page: p.page, renderTableId: p.tableId, rows: p.rows, repeatedHeaderRows: p.repeatedHeaderRows, ...(p.continuationOfRow !== undefined ? { continuationOfRow: p.continuationOfRow } : {}) })), rows: rowsOut, cells, nested: res.nested,
    ...(res.cellNotes.length ? { cellNotes: res.cellNotes } : {}), ...(res.firstMismatch ? { firstMismatch: res.firstMismatch } : {}), ...(res.skippedRenderTables ? { skippedRenderTables: res.skippedRenderTables } : {}), ...(res.coarsenFailure ? { refinedGridFailure: res.coarsenFailure } : {}),
  };
  Object.assign(out, confidenceOf(out, pcs));
  return out;
}

const LOW_FLAGS = new Set(['TEXT_MISMATCH', 'RENDER_COUNT_MISMATCH', 'NOT_RENDERED']);
const MEDIUM_FLAGS = new Set(['CELL_TOKEN_SPLIT_ACROSS_LINES', 'CELL_TEXT_OUTSIDE_EXACT_ROW', 'ORDER_ONLY', 'ROW_SPLIT_ACROSS_PAGES', 'NESTED_RENDERED_AS_REFINED_GRID', 'CANT_SPLIT_NOT_HONOURED', 'RENDER_TABLES_SKIPPED_BEFORE', 'COLUMN_BOUNDARIES_DIFFER_ACROSS_PIECES', 'VMERGE_ACROSS_PAGES_POSSIBLE', 'BORDERLESS_RENDER_POSSIBLE']);
/** categorical (design 3.11): HIGH = PAIRED / PAIRED_SPILLS with no flag below, every render piece HIGH; MEDIUM = a MEDIUM flag, or a render piece that is not HIGH; LOW = PARTIAL / UNPAIRED / AMBIGUOUS or a LOW flag. The basis is listed. */
function confidenceOf(t, pcs) {
  if (t.status !== 'PAIRED' && t.status !== 'PAIRED_SPILLS') return { confidence: 'LOW', confidenceBasis: [`status ${t.status}`, ...t.flags.filter(f => LOW_FLAGS.has(f)).map(f => `flag ${f}`)] };
  const low = t.flags.filter(f => LOW_FLAGS.has(f)); if (low.length) return { confidence: 'LOW', confidenceBasis: low.map(f => `flag ${f}`) };
  const basis = ['every row paired']; const med = t.flags.filter(f => MEDIUM_FLAGS.has(f)); const weakPiece = pcs.filter(p => p && p.t.confidence && p.t.confidence !== 'HIGH').map(p => `render piece ${p.t.id} is ${p.t.confidence}`);
  if (med.length || weakPiece.length) return { confidence: 'MEDIUM', confidenceBasis: [...basis, ...med.map(f => `flag ${f}`), ...weakPiece] };
  return { confidence: 'HIGH', confidenceBasis: [...basis, 'no ambiguity flag', 'every render piece HIGH'] };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, renderRows, cellEq, matchTokens, rowEq, rowTextEq, concatEq, coarsen, pairDocxTables, confidenceOf };
