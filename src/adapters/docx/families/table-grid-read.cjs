'use strict';

const { columnRead } = require('./table-column.cjs');

/**
 * GH #371: the per-cell table-merge geometry (gridSpan/rowSpan) for the `read_tables` READ tool.
 * No new driver code: the HTML projection already carries colspan/rowspan per cell (inventory.cjs
 * `parseBlocks`); this module maps each HTML cell to its driver cell position (`columnRead`,
 * table-column.cjs -- the SAME per-table reconciliation of horizontal grid-gap placeholders the
 * column WRITE family already trusts, M5/GH#291 LIVE-measured) so `read_tables` can attach the
 * geometry to the SAME cell object `cellOf()` returns.
 *
 * `driverIndexOf` below is a DELIBERATE, NARROWER cousin of table-column.cjs's `gridOf`: it walks
 * the same per-row column-position bookkeeping (vertical-merge continuations advance the position
 * and the driver index the same way) but DROPS `gridOf`'s final "every row is the same total
 * width" gate. That gate exists for the column family's own purpose (a stable logical grid to
 * insert/delete a column against) and does not apply here -- a cell's OWN span is a property of
 * that cell, not of whether every other row in the table happens to add up to the same width.
 * MEASURED (gh250-docx-table-row-insert-release.test.cjs, "MERGED ROW (horizontal)"): a row insert
 * takes the target row's PHYSICAL cell count, not its logical width -- the inserted empty row is
 * `span 1` while the row it was inserted beside is `span 2`, a legitimate, by-design ragged grid.
 * Reusing `gridOf` as-is made that ordinary, already-covered write operation flip every OTHER row's
 * merge geometry (including untouched ones) to `null`, because `gridOf` fails the whole table on
 * the width mismatch -- RED on an existing, unrelated acceptance test. `driverIndexOf` does not
 * reproduce that gate, so the same table now reconciles.
 *
 * Granularity: PER TABLE (via `columnRead`'s own per-table loop) for the gap-placeholder
 * reconciliation; a table whose grid-gap shape is itself unreconcilable still returns `null` for
 * every cell in the WHOLE document (columnRead's own document-wide bail), same as its write-side
 * callers. A table with vertical merges or horizontal colspans but no grid gap never reaches that
 * gate at all (tableReadWithVerticalMerges, which columnRead falls back to, does not require
 * uniform row width either -- see its own header comment).
 *
 * A continuation cell (the covered part of a vertical merge, or a horizontal grid-gap placeholder)
 * carries no span claim of its own -- `{ continuation: true }`, never a guessed 1x1.
 *
 * `gaps` (a TRAILING placeholder run's width, columnRead's own per-row scalar) is deliberately NOT
 * a parameter here, even though `gridOf` (the cousin) takes it: `gridOf` only ever reads it AFTER
 * its own per-row column-position walk, to total `rowWidth + gaps[r]` for the uniform-width gate
 * this function already drops (see above). A LEADING placeholder run (`leads[r]`) is the one that
 * shifts a row's real cells and IS read, identically to `gridOf`. Measured offline (not merely read
 * from `gridOf`): test/acceptance/gh371-table-grid-read-gap-no-drift.test.cjs runs a vertical merge
 * next to a trailing gap, and a vertical merge next to a leading gap -- every real cell's merge
 * geometry lands on its own driver cell in both, confirming a trailing gap cannot drift anything
 * (it is read only after every real cell of its row is already indexed).
 */
function driverIndexOf(html, leads = []) {
  const rows = html.rows || [];
  const active = []; // open vertical merges still owed a continuation gap: { start, span, until }
  const driverIndex = [];
  for (let r = 0; r < rows.length; r += 1) {
    const contGaps = active.filter(a => a.until >= r).sort((x, y) => x.start - y.start);
    let pos = leads[r] || 0;
    let gi = 0;
    let di = 0;
    const rowDriverIndex = [];
    for (const c of rows[r]) {
      while (gi < contGaps.length && contGaps[gi].start === pos) { pos += contGaps[gi].span; di += 1; gi += 1; }
      const span = c.span || 1;
      const rowspan = c.rowspan || 1;
      rowDriverIndex.push(di);
      pos += span;
      di += 1;
      if (rowspan > 1) active.push({ start: pos - span, span, until: r + rowspan - 1 });
    }
    driverIndex.push(rowDriverIndex);
  }
  return driverIndex;
}

function tableCellSpansOf(inv) {
  const read = columnRead(inv);
  if (!read.ok) return { ok: false, reason: read.reason };
  const byAt = new Map();
  for (let ti = 0; ti < read.html.length; ti += 1) {
    const rows = read.html[ti].rows || [];
    const driverIndex = driverIndexOf(read.html[ti], read.leads[ti]);
    for (let r = 0; r < rows.length; r += 1) {
      const row = rows[r];
      const di = driverIndex[r] || [];
      for (let k = 0; k < row.length; k += 1) {
        byAt.set(`${ti}:${r}:${di[k]}`, { gridSpan: row[k].span || 1, rowSpan: row[k].rowspan || 1 });
      }
    }
  }
  return { ok: true, byAt };
}

/** The merge-geometry value for ONE driver cell (ti, ri, ci), from an already-computed `tableCellSpansOf()` result. */
function cellMergeOf(spans, ti, ri, ci) {
  if (!spans.ok) return null;
  return spans.byAt.get(`${ti}:${ri}:${ci}`) || { continuation: true };
}

module.exports = { tableCellSpansOf, cellMergeOf };
