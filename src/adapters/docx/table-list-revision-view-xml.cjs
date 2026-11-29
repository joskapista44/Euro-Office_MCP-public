'use strict';

/**
 * GH #480 U2 (parent #467, tracker #370), "a mert alapon" (U1
 * LIVE finding, internal tracker): read_text's `views.original`/`markup` for a TABLE CELL or LIST
 * ITEM, from the STORED package's own `<w:ins>`/`<w:del>` -- the same pattern as
 * table-row-cell-props-xml.cjs / cross-reference-xml.cjs: positional reconciliation (the Nth
 * live table/list = the Nth stored `<w:tbl>`/numbered-paragraph-run), trusted ONLY when the
 * live FINAL text (what the cell/item reads TODAY, deletions already excluded) matches the
 * stored package's own reconstructed final text at every position -- never a guess.
 *
 * U1 LIVE measurement (prod, internal tracker) this unit answers: `reject_all_changes`/`accept_all_changes`
 * (the TERMÉK path, GH #472/#473) already restore a table cell and a list item correctly in the
 * stored file -- the engine/stored package KNOWS the original, only `read_text`'s own per-block
 * reconstruction never attempted it for these two block kinds (the v1 boundary this unit fills).
 *
 * NAMED LIMIT (no XML-parser helper exists ANYWHERE in this codebase to reuse -- every sibling
 * module writes its own narrow, regex-based tokenizer; this one is no exception): a run spanning
 * BOTH a `<w:ins>` and a nested `<w:del>` (or vice versa -- a formatting-revision-on-top-of-a-
 * text-revision) is NOT walked recursively; its own nested ins/del is invisible to this reader
 * (documented, not silently wrong: the OUTER token's text still counts toward that token's own
 * view, so the reconciliation's own FINAL-text check would still mismatch and refuse, rather than
 * silently drop content). A cell holding a NESTED table is never read for revisions (hasNested,
 * same v1 boundary table-row-cell-props-xml.cjs's own `storedTablesIn` already documents).
 */

const { unescapeXmlOrEmpty: unescapeXml } = require('../../shared/xml-entities.cjs');
const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const UNRECONCILED = 'UNOBSERVABLE:stored-package-unreconciled';

/**
 * A `<w:p>` (or table-cell / list-item) XML fragment's own original/final/markup text, walked
 * run-by-run in document order -- `original`: every `<w:ins>` excluded, every `<w:del>` kept
 * (its `<w:delText>`); `final`: the opposite (read_text's own GH #418 "final" meaning: deletions
 * excluded, insertions kept); `markup`: both kept, `{+inserted+}`/`{-deleted-}` marked -- the SAME
 * marker read-tools.cjs's own `textOf`/`markupOf` already uses for paragraph/heading blocks
 * (read-tools.cjs:755), reused here so a caller cannot tell a table/list markup string apart from
 * a paragraph one by its marking convention. `revisions`: every ins/del's own `{kind, id, author,
 * date, text}` (`id`/`author`/`date` from the run's own `w:id`/`w:author`/`w:date` attributes,
 * null when absent -- used by the B-part stable-key lookup, not by the views themselves).
 */
function revisionViewsOfFragment(xml) {
  const revisions = [];
  const paras = [...String(xml || '').matchAll(/<w:p(?=[\s>])[^>]*>[\s\S]*?<\/w:p>/g)].map(m => m[0]);
  const origByPara = []; const finalByPara = []; const markupByPara = [];
  const attrOf = (attrs, name) => { const m = new RegExp(`\\bw:${name}="([^"]*)"`).exec(attrs || ''); return m ? unescapeXml(m[1]) : null; };
  for (const p of paras) {
    const tokenRe = /<w:ins\b([^>]*)>([\s\S]*?)<\/w:ins>|<w:del\b([^>]*)>([\s\S]*?)<\/w:del>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g;
    let m; const o = []; const f = []; const mk = [];
    while ((m = tokenRe.exec(p))) {
      if (m[1] !== undefined) {
        const text = unescapeXml([...m[2].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(t => t[1]).join(''));
        if (text) {
          revisions.push({ kind: 'ins', id: attrOf(m[1], 'id'), author: attrOf(m[1], 'author'), date: attrOf(m[1], 'date'), text });
          f.push(text); mk.push(`{+${text}+}`);
        }
      } else if (m[3] !== undefined) {
        const text = unescapeXml([...m[4].matchAll(/<w:delText(?: [^>]*)?>([^<]*)<\/w:delText>/g)].map(t => t[1]).join(''));
        if (text) {
          revisions.push({ kind: 'del', id: attrOf(m[3], 'id'), author: attrOf(m[3], 'author'), date: attrOf(m[3], 'date'), text });
          o.push(text); mk.push(`{-${text}-}`);
        }
      } else if (m[5] !== undefined) {
        const text = unescapeXml(m[5]);
        o.push(text); f.push(text); mk.push(text);
      }
    }
    origByPara.push(o.join('')); finalByPara.push(f.join('')); markupByPara.push(mk.join(''));
  }
  return { original: norm(origByPara.join(' ')), final: norm(finalByPara.join(' ')), markup: norm(markupByPara.join(' ')), revisions };
}

/**
 * The stored TOP-LEVEL tables, revision-aware per cell -- the SAME `<w:tbl>/<w:tr>/<w:tc>`
 * token-stack walk table-row-cell-props-xml.cjs's own `storedTablesIn` uses (depth-aware, a
 * nested table never leaks into its parent's cell list), re-walked here (no shared helper exists
 * to import -- see this file's own header comment) because THIS reader needs each cell's
 * `<w:ins>`/`<w:del>` content, not its row/cell properties.
 */
function storedTablesWithRevisionsIn(documentXml) {
  const xml = String(documentXml || '');
  const tokens = [...xml.matchAll(/<w:tbl(?=[\s>])[^>]*>|<\/w:tbl>|<w:tr(?=[\s>])[^>]*>|<\/w:tr>|<w:tc(?=[\s>])[^>]*>|<\/w:tc>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const tables = [];
  const stack = [];
  for (const k of tokens) {
    const open = /^<w:(tbl|tr|tc)\b/.exec(k.t);
    const close = /^<\/w:(tbl|tr|tc)>/.exec(k.t);
    if (open) {
      const node = { kind: open[1], contentStart: k.end, children: [], depth: stack.length };
      if (stack.length) stack[stack.length - 1].children.push(node);
      stack.push(node);
      if (open[1] === 'tbl' && node.depth === 0) tables.push(node);
    } else if (close && stack.length) {
      const node = stack.pop();
      node.contentEnd = k.at;
    }
  }
  const slice = n => xml.slice(n.contentStart, n.contentEnd === undefined ? xml.length : n.contentEnd);
  return tables.map(tbl => ({
    rows: tbl.children.filter(c => c.kind === 'tr').map(tr => ({
      cells: tr.children.filter(c => c.kind === 'tc').map(tc => {
        const hasNested = tc.children.some(c => c.kind === 'tbl');
        if (hasNested) return { hasNested: true, original: null, final: null, markup: null, revisions: [] };
        return { hasNested: false, ...revisionViewsOfFragment(slice(tc)) };
      }),
    })),
  }));
}

/**
 * The stored LIST groups, revision-aware per item: consecutive, non-table `<w:p>` elements each
 * carrying a `<w:numPr>` form one group (any numId -- the reconciliation below, not this walk,
 * is the safety net: a wrong grouping simply fails to reconcile and the caller falls back to the
 * RAW text, never a silently wrong reconstruction). A non-numbered paragraph, or crossing into a
 * table, ends the current group.
 */
function storedListsWithRevisionsIn(documentXml) {
  const xml = String(documentXml || '');
  const tableRanges = [...xml.matchAll(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g)].map(m => [m.index, m.index + m[0].length]);
  const inTable = idx => tableRanges.some(([s, e]) => idx >= s && idx < e);
  const lists = [];
  let current = null;
  for (const m of xml.matchAll(/<w:p(?=[\s>])[^>]*>[\s\S]*?<\/w:p>/g)) {
    if (inTable(m.index)) { current = null; continue; }
    const p = m[0];
    const hasNumPr = /<w:pPr\b[^>]*>[\s\S]*?<w:numPr\b[\s\S]*?<\/w:numPr>[\s\S]*?<\/w:pPr>/.test(p);
    if (!hasNumPr) { current = null; continue; }
    if (!current) { current = { items: [] }; lists.push(current); }
    current.items.push(revisionViewsOfFragment(p));
  }
  return lists;
}

/** live top-level `kind:'table'` blocks (RAW inventory shape, `b.rows[r][c].text`) against the
 * stored ones, on the FINAL text (what `read_text` reports today) -- `{ok, reason}`. */
function reconcileTablesForViews(liveTableBlocks, storedTables) {
  const live = Array.isArray(liveTableBlocks) ? liveTableBlocks : [];
  if (live.length !== storedTables.length) return { ok: false, reason: `live-document-differs-from-stored-package: table-count live=${live.length} stored=${storedTables.length}` };
  for (let ti = 0; ti < live.length; ti += 1) {
    const lr = live[ti].rows || []; const sr = storedTables[ti].rows;
    if (lr.length !== sr.length) return { ok: false, reason: `live-document-differs-from-stored-package: row-count table=${ti} live=${lr.length} stored=${sr.length}` };
    for (let ri = 0; ri < lr.length; ri += 1) {
      if (lr[ri].length !== sr[ri].cells.length) return { ok: false, reason: `live-document-differs-from-stored-package: cell-count table=${ti} row=${ri} live=${lr[ri].length} stored=${sr[ri].cells.length}` };
      for (let ci = 0; ci < lr[ri].length; ci += 1) {
        const sc = sr[ri].cells[ci];
        if (sc.hasNested) continue;
        if (norm(lr[ri][ci].text) !== sc.final) return { ok: false, reason: `live-document-differs-from-stored-package: cell-final-text table=${ti} row=${ri} cell=${ci} live=${JSON.stringify(norm(lr[ri][ci].text).slice(0, 30))} stored=${JSON.stringify(String(sc.final).slice(0, 30))}` };
      }
    }
  }
  return { ok: true, reason: null };
}

/** live top-level `kind:'list'` blocks (`b.items[i].text`) against the stored groups, on the
 * FINAL text -- `{ok, reason}`. */
function reconcileListsForViews(liveListBlocks, storedLists) {
  const live = Array.isArray(liveListBlocks) ? liveListBlocks : [];
  if (live.length !== storedLists.length) return { ok: false, reason: `live-document-differs-from-stored-package: list-count live=${live.length} stored=${storedLists.length}` };
  for (let li = 0; li < live.length; li += 1) {
    const litems = live[li].items || []; const sitems = storedLists[li].items;
    if (litems.length !== sitems.length) return { ok: false, reason: `live-document-differs-from-stored-package: list-item-count list=${li} live=${litems.length} stored=${sitems.length}` };
    for (let ii = 0; ii < litems.length; ii += 1) {
      if (norm(litems[ii].text) !== sitems[ii].final) return { ok: false, reason: `live-document-differs-from-stored-package: list-item-final-text list=${li} item=${ii} live=${JSON.stringify(norm(litems[ii].text).slice(0, 30))} stored=${JSON.stringify(String(sitems[ii].final).slice(0, 30))}` };
    }
  }
  return { ok: true, reason: null };
}

/**
 * Attaches `originalRows`/`markupRows` (string[][], parallel to the live `rows`) to every
 * top-level `kind:'table'` block, and `originalItems`/`markupItems` (string[], parallel to
 * `items`) to every `kind:'list'` block -- ONLY when that block's own table/list reconciled
 * (see above); an unreconciled block keeps neither field (the caller's existing RAW fallback is
 * untouched, never a guessed value). Also attaches `cellRevisions`/`itemRevisions` (the raw
 * `{kind,id,author,date,text}[]` per cell/item, parallel shape) for the B-part stable-key lookup.
 * Operates on the RAW inventory `blocks` (object-shaped rows/items, BEFORE read_text's own
 * `textOf` flattens them to strings) -- new frozen objects, the input is never mutated.
 * Returns `{ blocks, tablesReconciled, tablesReason, listsReconciled, listsReason, tableCount,
 * listCount }`. `documentXml` null/unreadable -> neither kind reconciles, `unavailableReason`
 * names why.
 */
function attachTableListRevisionViews(blocks, documentXml, unavailableReason) {
  const live = Array.isArray(blocks) ? blocks : [];
  const liveTables = live.filter(b => b.kind === 'table');
  const liveLists = live.filter(b => b.kind === 'list');
  let storedTables = null; let storedLists = null;
  let tablesReconciled = false; let tablesReason = unavailableReason || 'stored-read-unavailable';
  let listsReconciled = false; let listsReason = unavailableReason || 'stored-read-unavailable';
  if (typeof documentXml === 'string') {
    storedTables = storedTablesWithRevisionsIn(documentXml);
    const tRec = reconcileTablesForViews(liveTables, storedTables);
    tablesReconciled = tRec.ok; tablesReason = tRec.reason;
    storedLists = storedListsWithRevisionsIn(documentXml);
    const lRec = reconcileListsForViews(liveLists, storedLists);
    listsReconciled = lRec.ok; listsReason = lRec.reason;
  }
  let tableOrdinal = -1; let listOrdinal = -1;
  const newBlocks = live.map(b => {
    if (b.kind === 'table') {
      tableOrdinal += 1;
      if (!tablesReconciled) return b;
      const st = storedTables[tableOrdinal];
      return Object.freeze({
        ...b,
        originalRows: Object.freeze(st.rows.map(r => Object.freeze(r.cells.map(c => (c.hasNested ? null : c.original))))),
        markupRows: Object.freeze(st.rows.map(r => Object.freeze(r.cells.map(c => (c.hasNested ? null : c.markup))))),
        cellRevisions: Object.freeze(st.rows.map(r => Object.freeze(r.cells.map(c => Object.freeze(c.hasNested ? [] : c.revisions.slice()))))),
      });
    }
    if (b.kind === 'list') {
      listOrdinal += 1;
      if (!listsReconciled) return b;
      const st = storedLists[listOrdinal];
      return Object.freeze({
        ...b,
        originalItems: Object.freeze(st.items.map(it => it.original)),
        markupItems: Object.freeze(st.items.map(it => it.markup)),
        itemRevisions: Object.freeze(st.items.map(it => Object.freeze(it.revisions.slice()))),
      });
    }
    return b;
  });
  return { blocks: Object.freeze(newBlocks), tablesReconciled, tablesReason, listsReconciled, listsReason, tableCount: liveTables.length, listCount: liveLists.length };
}

module.exports = {
  revisionViewsOfFragment, storedTablesWithRevisionsIn, storedListsWithRevisionsIn,
  reconcileTablesForViews, reconcileListsForViews, attachTableListRevisionViews, UNRECONCILED,
};
