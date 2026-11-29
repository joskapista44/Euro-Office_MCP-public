'use strict';

/**
 * GH #466 U1-G7: the STORED verify of the table properties that have no live read -- format_table `alignment` / `cellSpacingTwips` and format_table_cell `verticalAlign` -- judged on the SAVED package's
 * top-level tables (table-props-stored-xml.cjs), before vs after the write, by VALUE (the engine re-serialises parts on a real write, so bytes are never compared).
 *
 * The target is found in the stored tables the way the live planner finds it: the table (format_table) / the cell (format_table_cell) whose normalised cell text is `anchorText`, scoped by `tableAnchor` when given; exactly one hit
 * in the BEFORE package, else NOT_MEASURED with the named reason (never a guess). Then: the target holds EXACTLY the requested value, every other stored table property and every cell text is unchanged, and the table / row / cell
 * structure did not move. `alignment: left` is the OOXML default and the engine drops the w:jc (LIVE): an absent w:jc and `left` are the SAME effective value everywhere (`effectiveJc`).
 * Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches: [{ part, want, have }], failureReason, stored }.
 */

const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const effectiveJc = jc => (jc === null || jc === undefined || jc === 'left' ? 'left' : jc);
const hasText = (t, text) => t.rows.some(r => r.cells.some(c => c.text === text));

/** the target of `op` in a stored-table list: { ok: true, ti, ri?, ci? } | { ok: false, reason } */
function locate(tables, op) {
  const anchor = op.tableAnchor === null || op.tableAnchor === undefined ? null : norm(op.tableAnchor);
  const text = norm(op.anchorText);
  let scoped = tables.map((t, ti) => ({ t, ti }));
  if (anchor !== null) { scoped = scoped.filter(x => hasText(x.t, anchor)); if (scoped.length !== 1) return { ok: false, reason: scoped.length ? 'stored-table-anchor-ambiguous' : 'stored-table-anchor-not-found' }; }
  if (op.intent === 'format_table_cell') {
    const hits = [];
    for (const { t, ti } of scoped) t.rows.forEach((r, ri) => r.cells.forEach((c, ci) => { if (c.text === text) hits.push({ ti, ri, ci }); }));
    return hits.length === 1 ? { ok: true, ...hits[0] } : { ok: false, reason: hits.length ? 'stored-cell-ambiguous' : 'stored-cell-not-found' };
  }
  const hits = scoped.filter(x => hasText(x.t, text));
  return hits.length === 1 ? { ok: true, ti: hits[0].ti } : { ok: false, reason: hits.length ? 'stored-table-ambiguous' : 'stored-table-not-found' };
}

/** every comparable fact of one table, flat: { 'jc', 'cellSpacing', 'r<i>c<j>.vAlign', 'r<i>c<j>.text', 'rows', 'r<i>.cells' } */
function factsOf(t) {
  const o = { jc: effectiveJc(t.jc), cellSpacing: JSON.stringify(t.cellSpacing), rows: t.rows.length };
  t.rows.forEach((r, ri) => { o[`r${ri}.cells`] = r.cells.length; o[`r${ri}.cantSplit`] = r.cantSplit === true; r.cells.forEach((c, ci) => { o[`r${ri}c${ci}.vAlign`] = c.vAlign; o[`r${ri}c${ci}.text`] = c.text; }); });
  return o;
}

function storedTablePropsVerify(op, before, after) {
  const fields = (op && op.fields) || {};
  const asked = op && op.intent === 'set_table_dimensions' ? (fields.rowFlags !== undefined ? ['rowFlags'] : []) : op && op.intent === 'format_table' ? ['alignment', 'cellSpacingTwips'].filter(f => fields[f] !== undefined) : (op && op.intent === 'format_table_cell' && fields.verticalAlign !== undefined ? ['verticalAlign'] : []);
  if (!asked.length) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-stored-table-property-request', stored: null };
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-tables-unreadable', stored: null };
  const at = locate(before, op);
  if (!at.ok) return { status: 'NOT_MEASURED', mismatches: [], failureReason: `before-${at.reason}`, stored: null };
  const mismatches = [];
  if (op.intent === 'set_table_dimensions' && fields.rowFlags.some(f => !before[at.ti].rows[f.row])) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'before-stored-row-not-found', stored: null };
  if (after.length !== before.length) return { status: 'MISMATCH', mismatches: [{ part: 'table-count', want: before.length, have: after.length }], failureReason: null, stored: null };
  const post = locate(after, op);
  if (!post.ok) return { status: 'NOT_MEASURED', mismatches: [], failureReason: `after-${post.reason}`, stored: null };
  if (post.ti !== at.ti || (at.ri !== undefined && (post.ri !== at.ri || post.ci !== at.ci))) mismatches.push({ part: 'target-position', want: at, have: post });
  const tgtKey = (t, ri, ci) => `t${t}${ri === undefined ? '' : `.r${ri}c${ci}`}`;
  // the expected facts: the BEFORE facts with ONLY the requested fields replaced
  before.forEach((tb, ti) => {
    const want = factsOf(tb); const have = factsOf(after[ti]);
    if (ti === at.ti) {
      if (op.intent === 'set_table_dimensions') {
        for (const f of fields.rowFlags) want[`r${f.row}.cantSplit`] = f.cantSplit;
      } else if (op.intent === 'format_table') {
        if (fields.alignment !== undefined) want.jc = fields.alignment;
        if (fields.cellSpacingTwips !== undefined) want.cellSpacing = JSON.stringify({ w: String(fields.cellSpacingTwips), type: 'dxa' });
      } else if (fields.verticalAlign !== undefined) want[`r${at.ri}c${at.ci}.vAlign`] = fields.verticalAlign;
    }
    for (const k of new Set([...Object.keys(want), ...Object.keys(have)])) {
      if (want[k] !== have[k]) {
        const requested = ti === at.ti && ((op.intent === 'set_table_dimensions' && fields.rowFlags.some(f => k === `r${f.row}.cantSplit`)) || (op.intent === 'format_table' && ((k === 'jc' && fields.alignment !== undefined) || (k === 'cellSpacing' && fields.cellSpacingTwips !== undefined))) || (op.intent === 'format_table_cell' && k === `r${at.ri}c${at.ci}.vAlign`));
        mismatches.push({ part: requested ? `${tgtKey(ti, at.ri, at.ci)}.${k}` : `${tgtKey(ti)}.${k} (must not change)`, want: want[k], have: have[k] });
      }
    }
  });
  const T = after[at.ti];
  const stored = {};
  if (op.intent === 'set_table_dimensions') {
    stored.rowFlags = fields.rowFlags.map(f => ({ row: f.row, cantSplit: T.rows[f.row] ? T.rows[f.row].cantSplit === true : null }));
  } else if (op.intent === 'format_table') {
    if (fields.alignment !== undefined) stored.alignment = T.jc;
    if (fields.cellSpacingTwips !== undefined) stored.cellSpacingTwips = T.cellSpacing && T.cellSpacing.type === 'dxa' && /^\d+$/.test(String(T.cellSpacing.w)) ? Number(T.cellSpacing.w) : null;
  } else stored.verticalAlign = T.rows[at.ri].cells[at.ci].vAlign;
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored };
}

module.exports = { storedTablePropsVerify, locate, factsOf, effectiveJc };
