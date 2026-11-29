'use strict';

/**
 * R2: the XLSX READ implementation, moved verbatim from read-tools.cjs: the readLive request of each operation
 * (xlsxRequest), the projections (XLSX_PROJECTIONS, readRange and the chart-label / point-style helpers) and the
 * format record readOnce runs (FORMAT: inventory / read / project / complete). Nothing here touches the DOCX side.
 */

const xlsxInventory = require('../adapters/xlsx/inventory.cjs');
const { projectCfRead } = require('../adapters/xlsx/families/cf-read.cjs');
const { projectLayoutRead, layoutExtent } = require('../adapters/xlsx/families/layout-read.cjs');
const { projectPanesRead } = require('../adapters/xlsx/families/panes-read.cjs');
const { projectSheetStateRead } = require('../adapters/xlsx/families/sheet-state-read.cjs');
const { projectPageSetupRead } = require('../adapters/xlsx/families/page-read.cjs');
const { projectPrintAreaRead } = require('../adapters/xlsx/families/print-area-read.cjs');
const { projectDefinedNamesRead } = require('../adapters/xlsx/families/defined-names-read.cjs');
const { projectFilterRead } = require('../adapters/xlsx/families/filter-read.cjs');
const { projectCommentsRead } = require('../adapters/xlsx/families/comments-read.cjs');
const { projectTablesRead } = require('../adapters/xlsx/families/tables-read.cjs');
const { projectPrintRenderingRead } = require('../adapters/xlsx/families/print-rendering-read.cjs');
const { projectProtectionRead } = require('../adapters/xlsx/families/protection-read.cjs');
const { projectHyperlinksRead } = require('../adapters/xlsx/families/hyperlinks-read.cjs');
const { projectArrayFormulasRead, readRequest: arrayFormulasRequest } = require('../adapters/xlsx/families/array-formula-read.cjs');
const { projectEffectiveFillRead } = require('../adapters/xlsx/families/effective-fill-read.cjs');
const { parseRange, cellsOf } = require('../adapters/xlsx/a1.cjs');
const { reAnchoredFormula, rangeFirstCellAddr } = require('../adapters/xlsx/families/validation.cjs');

/** The readLive request an XLSX operation needs (the driver's own request fields). read_range is a pure window read, so it
 * is eligible for the tiered observation: above the full-read bound (MAX_READ_CELLS) the driver reads only the requested
 * window instead of a whole-workbook read that truncates before reaching it (GitHub #72: every cell came back
 * `read: false`). `windowStyle` lets a style read of that window through -- a read asserts no preservation, and the window
 * style read is bounded by the window cell count. At or below the bound the full read runs unchanged (tierOf). */
function xlsxRequest(operation, a) {
  // GH #327 (U5): the SAME window also asks the protection axis for its own range -- read_range's own
  // redaction (readRange() below) needs cells.hidden for exactly this sheet+range, not the whole sheet.
  if (operation === 'read_range') return { tiered: true, readOnly: true, windowStyle: a.style === true, windows: [{ sheet: a.sheet, range: a.range, format: a.format === true, style: a.style === true }], protectionRanges: [{ sheet: a.sheet, range: a.range }] };
  if (operation === 'read_validations') return { windows: [], validationRanges: [{ sheet: a.sheet, range: a.range }] };
  if (operation === 'read_conditional_formats') return { windows: [], cfRanges: [{ sheet: a.sheet, range: a.range }] };
  // GH #363 2nd unit: the request carries the EXPANDED cell list (cellsOf, already bounded to
  // <=200 by checkEffectiveFillBound) -- the Bridge handler iterates the given A1 list directly,
  // no range-walk inside the patched editor.
  if (operation === 'read_effective_fill') return { windows: [], compiledStyleRanges: [{ sheet: a.sheet, range: a.range, cells: cellsOf(parseRange(a.range)) }] };
  if (operation === 'read_layout') return { windows: [], layout: [{ sheet: a.sheet, ...layoutExtent(a.range) }] };
  if (operation === 'read_freeze_panes') return { windows: [], panes: true };
  // GH #133: every sheet's visibility (the sheetVisibility axis) and the active sheet's name (carried by the panes block); both existing axes.
  if (operation === 'read_sheet_state') return { windows: [], panes: true, sheetVisibility: true };
  if (operation === 'read_print_area') return { windows: [], dependents: true };
  if (operation === 'read_defined_names') return { windows: [], dependents: true };
  if (operation === 'read_page_setup') return { windows: [], pageSheets: [a.sheet], printSheets: [a.sheet], printLayout: true };
  if (operation === 'read_filter') return { windows: [], filterSheets: [a.sheet], filterColor: true };
  if (operation === 'read_comments') return { windows: [], commentSheets: [a.sheet] };
  if (operation === 'read_tables') return { windows: [], tableSheets: [a.sheet] };
  if (operation === 'read_print_rendering') return { windows: [], printPageSheets: [a.sheet] };
  // GH #338-#342 (/24 only, W1): the SAME request also asks the workbook-level structure lock, task-wide --
  // one value, not per-sheet, additive to the existing per-sheet/per-range axis below.
  if (operation === 'read_protection') return typeof a.range === 'string' ? { windows: [], protectionRanges: [{ sheet: a.sheet, range: a.range }], workbookProtection: true } : { windows: [], protectionSheets: [a.sheet], workbookProtection: true };
  if (operation === 'read_hyperlinks') return { windows: [], hyperlinkSheets: [a.sheet] };
  // X-O05/4: an omitted `sheet` reads every sheet's charts (the driver's own '*' convention, chartAsked.includes('*')) --
  // matching workbook_overview's all-sheets default, not a required argument like read_range/read_validations.
  if (operation === 'read_charts') return { windows: [], chartSheets: [a.sheet || '*'], chartStyle: true };
  // GH #140 U2: the SAME all-sheets '*' convention, requesting the driver's objectSheets axis --
  // the one create_pivot/refresh_pivot's own liveExtras() already requests on the WRITE side
  // (adapter.cjs objectSheets), no new driver reader.
  if (operation === 'read_pivots') return { windows: [], objectSheets: [a.sheet || '*'] };
  // X-O08 (/14): an omitted `sheet` reads every sheet's drawings -- the same all-sheets '*' convention
  // read_charts already uses, not a required argument like read_range/read_validations.
  if (operation === 'read_drawings') return { windows: [], drawingSheets: [a.sheet || '*'] };
  // GH #137 U1: the SAME runCells key format-run.cjs's own liveExtras() already builds for the WRITE
  // side (`{ sheet, cell }`), driving the SAME xlsx-driver.cjs readQuery runCells axis -- no new reader.
  if (operation === 'read_runs') return { windows: [], runCells: [{ sheet: a.sheet, cell: a.cell }] };
  // GH #343: the SAME arrayCells axis write_array_formula's liveExtras() asks (xlsx-driver.cjs readQuery), over the range + its ring.
  if (operation === 'read_array_formulas') return arrayFormulasRequest(a);
  return { windows: [] };
}

// `font.color` (GitHub #89, write-tools.cjs FORMAT_RANGE_RELEASED_KEYS): the public
// GetCharacters(1, len).GetFont().GetColor().GetRGB() passthrough -- an integer, or absent on a cell with no
// observable font (format.cjs's own font-unobservable gate). The channel order is RGB (matching
// write-tools.cjs's intOf / colour() convention) -- LIVE-MEASURED on the CAPABILITY path (X-B08,
// test/live/xlsx-xb08-color-roundtrip.live.cjs, LIVE r4, 2026-10-13: 9 colours incl. an asymmetric one,
// #3A7BC8, byte-identical to intOf(hex) after reopen; docs/CAPABILITY-COMPLETION-STATUS-20261012.md X-B08 row).
// The GH #89 product-surface LIVE harness re-confirms the same int through xlsx_execute_task / xlsx_read
// specifically, rather than re-deriving it from nothing.
const CELL_FIELDS = ['v', 'f', 'merge', 'nf', 'fill', 'bold', 'italic', 'wrap', 'rot', 'readingOrder', 'indent', 'shrink', 'font', 'align', 'border'];

// GitHub #72: the cell's value TYPE, so that a text "1." and a number 0.1 are told apart (`v` is always the displayed
// string). formula = a real formula (the inventory already folds a text literal that looks like one into f '');
// empty = no value; number = COUNT 1; text = COUNT 0; unknown = COUNT not read -- never guessed.
const typeOf = c => (c.f ? 'formula' : (c.v === null || c.v === '' ? 'empty' : (c.count === 1 ? 'number' : (c.count === 0 ? 'text' : 'unknown'))));

// GH #327 (U5): a protected sheet's hidden-formula cells -- the formula TEXT is redacted, never the value. A cell
// not of type 'formula' (no `f`, or an unread cell) is untouched either way; only the `f` field itself changes.
const degradeFormulas = (cells, reason) => cells.map(c => (c.type === 'formula' ? { ...c, f: `UNOBSERVABLE:protection-unread:${reason}` } : c));

/** `prot` = inv.protectionRangeReads[`${sheet}!${range}`]: undefined (not read, same as read_validations'
 * own convention) | a degraded 'UNOBSERVABLE:<reason>' string (the WHOLE protection read failed, fail-closed:
 * every formula in the window degrades too, never left readable on a guess) | { protected, forbids, cells }.
 * Unprotected, or protected but the cell's formula is not in `cells.hidden`: unchanged (the owner's
 * condition -- the VALUE is never touched, on any branch). */
function redactHiddenFormulas(cells, prot) {
  if (prot === undefined) return degradeFormulas(cells, 'not-read');
  if (typeof prot === 'string') return degradeFormulas(cells, prot.startsWith('UNOBSERVABLE:') ? prot.slice('UNOBSERVABLE:'.length) : prot);
  if (prot.protected !== true) return cells;
  const hidden = new Set((prot.cells && prot.cells.hidden) || []);
  return cells.map(c => (c.type === 'formula' && hidden.has(c.address) ? { ...c, f: 'REDACTED:hidden-formula-on-protected-sheet' } : c));
}

function readRange(inv, a) {
  if (!inv.sheets.some(s => s.name === a.sheet)) return { sheet: a.sheet, range: a.range, error: 'SHEET_NOT_FOUND' };
  // only the requested window's cells, row-major; an unread cell is said so, never defaulted
  const cells = cellsOf(parseRange(a.range)).map(address => {
    const c = inv.cells[xlsxInventory.key(a.sheet, address)];
    return c ? { address, ...Object.fromEntries(CELL_FIELDS.filter(k => k in c).map(k => [k, c[k]])), type: typeOf(c) } : { address, read: false };
  });
  const prot = inv.protectionRangeReads ? inv.protectionRangeReads[`${a.sheet}!${a.range}`] : undefined;
  return { sheet: a.sheet, range: a.range, cells: redactHiddenFormulas(cells, prot) };
}

const LABEL_FLAGS = Object.freeze(['showSerName', 'showCatName', 'showVal', 'showPercent']);
/**
 * GH #347 (CH02): the chart-level `dataLabels` is the chart-type element's own c:dLbls, which a series' (or point's) own
 * c:dLbls overrides -- after a chart-level SetShowDataLabels the flags read true while no point shows anything (LIVE r2,
 * docs/evidence/gh347-chart-labels-probe-live-r2-20261031.json). The old field stays (backward compatible) with its scope NAMED, and
 * `dataLabelsEffective` is summarised ONLY from the per-point effectiveLabels: the one four-flag state when every point agrees,
 * 'mixed' when they differ, a named 'UNOBSERVABLE:<reason>' when any of it is unreadable -- never derived from dataLabels.
 */
function effectiveLabelsSummary(eff) {
  if (eff === undefined) return 'UNOBSERVABLE:not-read';
  if (typeof eff === 'string') return eff;
  if (eff === null || typeof eff !== 'object') return 'UNOBSERVABLE:not-read';
  const points = Object.values(eff);
  if (points.length === 0) return 'UNOBSERVABLE:no-points';
  const unreadable = points.find(p => typeof p === 'string');
  if (unreadable !== undefined) return unreadable;
  if (!points.every(p => p !== null && typeof p === 'object' && LABEL_FLAGS.every(k => typeof p[k] === 'boolean'))) return 'UNOBSERVABLE:point-flags-incomplete';
  const first = points[0];
  return points.every(p => LABEL_FLAGS.every(k => p[k] === first[k])) ? Object.fromEntries(LABEL_FLAGS.map(k => [k, first[k]])) : 'mixed';
}
const withEffectiveLabelsSummary = c => (c !== null && typeof c === 'object' ? { ...c, dataLabelsScope: 'chart-group-setting', dataLabelsEffective: effectiveLabelsSummary(c.effectiveLabels), ...(c.pointStyles !== undefined ? { pointStyles: pointStylesOf(c.pointStyles) } : {}) } : c);
/**
 * GH #346: the data-point styles as the set_chart_style dataPoint target's mirror -- only the points that HOLD their own dPt (element present)
 * and every named gap (a string); a point without its own dPt inherits the series style and is not listed. A whole-axis gap (a string) passes
 * through. This filter never special-cases individual fields: it keeps the WHOLE value object whenever element !== 'absent', so on bridge
 * patchVersion /27+ (GH #346 AUTO-REPAIR, documentserver-patches/9.3.5.0/euro-office-bridge-v1/rev27-candidate) a dPt idx stored MORE THAN ONCE
 * rides straight through with its effective:{brush,pen} (the renderer's own first-document-order-match-wins entry, mirroring sdk-all.js's own
 * tie-break) and, only then, duplicated:{count,order} (every stored entry, in document order, fill/line read independently off its OWN spPr).
 * On patchVersion /20-/26 the SAME duplicate idx is still the old named gap, e.g. 'UNOBSERVABLE:BRIDGE:datapoint-ambiguous' (a string, caught
 * by the typeof check above, unchanged by the /27 fix).
 */
function pointStylesOf(p) {
  if (!p || typeof p !== 'object') return p;
  return Object.fromEntries(Object.entries(p).filter(([, v]) => typeof v === 'string' || (v && v.element !== 'absent')));
}

const XLSX_PROJECTIONS = Object.freeze({
  workbook_overview: inv => ({ sheets: inv.sheets.map(s => ({ name: s.name, index: s.index, used: s.used })) }),
  read_range: readRange,
  read_conditional_formats: projectCfRead,
  read_effective_fill: projectEffectiveFillRead,
  read_layout: projectLayoutRead,
  read_freeze_panes: projectPanesRead,
  read_sheet_state: projectSheetStateRead,
  read_page_setup: projectPageSetupRead,
  read_print_area: projectPrintAreaRead,
  read_defined_names: projectDefinedNamesRead,
  read_filter: projectFilterRead,
  read_comments: projectCommentsRead,
  read_tables: projectTablesRead,
  read_print_rendering: projectPrintRenderingRead,
  read_protection: projectProtectionRead,
  read_hyperlinks: projectHyperlinksRead,
  read_array_formulas: projectArrayFormulasRead,
  read_validations: (inv, a) => {
    const v = inv.validationReads ? inv.validationReads[`${a.sheet}!${a.range}`] : undefined;
    if (v === undefined) return { sheet: a.sheet, range: a.range, validation: 'UNOBSERVABLE:not-read' };
    if (typeof v !== 'object') return { sheet: a.sheet, range: a.range, validation: v };
    // L-22e: 'activeCell' is an internal field the write-side family's own identity check needs
    // (reAnchoredFormula(), validation.cjs) -- never part of this tool's own public contract. For
    // type 'custom' the raw formula1 the driver read is relative to the RULE'S OWN SHEET's current
    // active cell (measured), not this request's own range -- this tool re-anchors it to the
    // range's own first cell with the SAME helper the write-side identity check uses, BEFORE
    // stripping activeCell, so a caller never sees an active-cell-shifted formula. A fully-absolute
    // formula is unaffected (reAnchoredFormula()'s own fast path). An active cell that cannot be
    // resolved on a relative/mixed formula is a NAMED gap here too -- never the raw, misleading text.
    const { activeCell, ...rest } = v;
    if (rest.type !== 'xlValidateCustom' || typeof rest.formula1 !== 'string') return { sheet: a.sheet, range: a.range, validation: rest };
    const wantAt = rangeFirstCellAddr(a.range);
    const reAnchored = wantAt ? reAnchoredFormula(rest.formula1, activeCell, wantAt) : null;
    return { sheet: a.sheet, range: a.range, validation: { ...rest, formula1: reAnchored === null ? 'UNOBSERVABLE:active-cell-unresolvable' : reAnchored } };
  },
  // GH #137 U1: a plain field-select over inv.runReads (the SAME sheet!cell key format-run.cjs's own runKey()
  // uses) -- the bridge-free, PUBLIC-getter read already happened IN-SESSION (xlsx-driver.cjs readQuery's
  // runCells axis), this projection runs AFTER the session closed and makes no new call. `runMap` is either
  // the driver's own named gap string (e.g. 'UNOBSERVABLE:empty-cell') or `{ text, runs }` -- never a guessed
  // default on a gap, never an empty list standing in for "not read".
  read_runs: (inv, a) => {
    const v = inv.runReads ? inv.runReads[`${a.sheet}!${a.cell}`] : undefined;
    return { sheet: a.sheet, cell: a.cell, runMap: v === undefined ? 'UNOBSERVABLE:not-read' : v };
  },
  // X-O05/4 (design docs/X-O05-3-DATALABEL-READ-CONSUMER-DESIGN-20261013.md, point 1 + point 5 test plan):
  // a plain field-select over inv.chartReads -- the bridge reads already happened IN-SESSION (xlsx-driver.cjs's
  // chartReads), this projection runs AFTER the session closed and makes no new bridge call.
  read_charts: (inv, a) => {
    const reads = inv.chartReads || {};
    const names = a.sheet ? [a.sheet] : Object.keys(reads);
    return { sheets: names.map(name => {
      const r = reads[name];
      // a whole-sheet gap (sheet-missing, or any future whole-axis UNOBSERVABLE) is a string, never guessed as empty
      return typeof r === 'string' ? { sheet: name, charts: null, pivots: null, reason: r } : { sheet: name, charts: Array.isArray(r.charts) ? r.charts.map(withEffectiveLabelsSummary) : r.charts, pivots: r.pivots };
    }) };
  },
  // GH #140 U2 (#141 roadmap GO): a plain field-select over inv.objects -- the SAME content-proven
  // pivot read create_pivot/refresh_pivot's own gate() already consumes internally since M7-H
  // (pivot-source.cjs withProvenPivots()), now projected to the product READ surface for the first
  // time (GH #140 U1's own finding: until this unit, inv.objects had no READ consumer at all). No
  // new driver call: inv.objects is built unconditionally by inventory.cjs whenever objectSheets was
  // requested (xlsxRequest above). A whole-sheet gap (sheet-missing, or the read never asked for this
  // sheet's objects at all) is a string, never guessed as an empty list; a gap on ONE pivot inside an
  // otherwise-good sheet (one bad pivot-ref makes withProvenPivots() name the WHOLE sheet's pivots
  // axis, per its own module comment: "a per-pivot gap inside a list would pass the consumers that
  // check the axis only") surfaces the same way -- `o.pivots` itself a string in that case, not an
  // array -- so this handler treats it identically to a whole-sheet gap, never a partial/guessed list.
  read_pivots: (inv, a) => {
    const objs = inv.objects || {};
    const names = a.sheet ? [a.sheet] : Object.keys(objs);
    return { sheets: names.map(name => {
      const o = objs[name];
      // inv.objects only carries EXISTING sheets, so a name absent from inv.sheets is a missing sheet
      if (o === undefined) return { sheet: name, pivots: null, reason: (inv.sheets || []).some(s => s.name === name) ? 'UNOBSERVABLE:not-read' : 'UNOBSERVABLE:sheet-missing' };
      if (typeof o === 'string') return { sheet: name, pivots: null, reason: o };
      // GH #302 G2: the per-pivot rows when the driver read the axes (pivot-source.cjs pivotDetails) -- a richer pivot is
      // listed with its fields; an unproven source is that row's own named `source`, not the whole sheet's gap
      if (Array.isArray(o.pivotDetails)) return { sheet: name, pivots: o.pivotDetails.map(row => Object.fromEntries(Object.entries(row).filter(([k]) => k !== 'dataRef'))) };
      return typeof o.pivots === 'string' ? { sheet: name, pivots: null, reason: o.pivots } : { sheet: name, pivots: o.pivots };
    }) };
  },
  // X-O08 (/14): the SAME field-select-over-the-driver's-own-read convention read_charts already uses --
  // inv.drawingReads is generated IN-SESSION (xlsx-driver.cjs's drawingReads), this projection runs AFTER the
  // session closed and makes no new bridge call. Every field is already self-describing (a missing/throwing
  // getter or an unserved bridge capability is its own named 'UNOBSERVABLE:<why>' string on that ONE field,
  // never a guessed default) -- the whole per-sheet list is returned as-is, never filtered.
  //
  // GH #302 / #325 (G1 minimum, docs/GH302-PIVOT-CHART-DRAWING-LIVE-MATRIX-20261025.md rows C-03/D-02): the
  // PUBLIC GetWidth()/GetHeight() getters read an EXACT 0 x 0 after a reopen for a chart or a shape, while the
  // stored anchor (xdr:ext) is right -- a wrong value, not a missing one, so dget() upstream cannot name it
  // itself. The richer fix (read the saved package's own xdr:ext instead, same precedent as
  // ooxml/point-data-label-reader.cjs) needs the FILE BYTES; this read path (readOnce -> driver.readLive ->
  // this projection) never has them -- only the in-session public getters -- so that fix would mean plumbing
  // bytes through the whole xlsx_read call chain, out of this unit's scope. Minimum instead: report the
  // honest limit, never the unproven 0, on exactly this one field.
  read_drawings: (inv, a) => {
    const sizeUnobservedAfterReopen = d => (d && typeof d === 'object' && d.width === 0 && d.height === 0
      ? { ...d, width: 'UNOBSERVABLE:size-zero-after-reopen', height: 'UNOBSERVABLE:size-zero-after-reopen' }
      : d);
    const reads = inv.drawingReads || {};
    const names = a.sheet ? [a.sheet] : Object.keys(reads);
    return { sheets: names.map(name => {
      const r = reads[name];
      // a whole-sheet gap (sheet-missing, no-GetAllDrawings, ...) is a string, never guessed as empty
      return typeof r === 'string' ? { sheet: name, drawings: null, reason: r } : { sheet: name, drawings: Array.isArray(r) ? r.map(sizeUnobservedAfterReopen) : r };
    }) };
  },
});

const FORMAT = { inventory: xlsxInventory, read: (d, v) => d.readLive(null, xlsxRequest(v.operation, v.args)), project: (p, v) => XLSX_PROJECTIONS[v.operation](p, v.args), complete: p => p.complete === true };

module.exports = { FORMAT, xlsxRequest, readRange, XLSX_PROJECTIONS, effectiveLabelsSummary, pointStylesOf, CELL_FIELDS };
