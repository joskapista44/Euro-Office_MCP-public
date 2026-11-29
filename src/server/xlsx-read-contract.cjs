'use strict';

/**
 * R2: the XLSX half of the READ request contract -- the `xlsx_read` operation catalogue (moved verbatim from
 * read-tools.cjs: entries, order, evidence strings and schemas unchanged, so the published inputSchema is byte-identical)
 * and the XLSX-only argument checks that validateReadRequest runs after the shared stages (checkRange,
 * checkEffectiveFillBound, checkCell, in that order). MAX_READ_CELLS is read from the XLSX driver only when a range
 * is actually checked, so loading the catalogue (tools/list) never loads the driver.
 */

const { STATUS, FLAG, refuse } = require('./read-contract.cjs');
const { parseRange } = require('../adapters/xlsx/a1.cjs');

const SHEET = Object.freeze({ type: 'string', minLength: 1, maxLength: 31, description: 'worksheet name' });
const RANGE = Object.freeze({ type: 'string', pattern: '^[$]?[A-Za-z]{1,3}[$]?[1-9][0-9]{0,6}(:[$]?[A-Za-z]{1,3}[$]?[1-9][0-9]{0,6})?$', description: 'A1 range on that sheet, no sheet prefix' });
// GH #137 U1: a single A1 cell (no colon alternative -- unlike RANGE, a run-map is keyed by one cell, never a range)
const CELL = Object.freeze({ type: 'string', pattern: '^[$]?[A-Za-z]{1,3}[$]?[1-9][0-9]{0,6}$', description: 'a single A1 cell on that sheet, no sheet prefix, not a range' });

const OPERATIONS = Object.freeze({
  workbook_overview: { status: STATUS.ACCEPTED, args: {}, evidence: 'sheets + used range: M6-W0 LIVE probe F2-F6; M6-W1/W2' },
  read_range: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE, format: FLAG, style: FLAG }, optional: ['format', 'style'],
    evidence: 'v/f/count/merge: M6-W0 F2-F6; nf/fill: M6-W1B, X-F08/F10; style: M6 matrix W4 26/26, X-F02/F05/F07a; bold/italic/align/border/readingOrder/indent/shrink via DS Bridge B01/B02/B04/B05: DS-BRIDGE-INTERNAL-MIGRATION parity + cutover' },
  read_validations: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE }, evidence: 'range-level validation reader: M6 W6 (set/clear_validation)' },
  read_charts: { status: STATUS.ACCEPTED, args: { sheet: SHEET }, optional: ['sheet'],
    evidence: 'name/type/title/series/legend/axis-titles/dataLabels(chart-level): W7, X-O04; effectiveLabels (per-point, point->series->chart precedence) via chart.dataLabels.effective.read/v1: X-O05/4, status flip conditional on this round\'s LIVE acceptance (test/live/xlsx-xo05-4-chart-effective-labels-read.live.cjs) -- revert to PARTIAL if that run does not PASS; series[].markerStyle (scatter+lineNormal only) + chart-level gridlinesColor via chart.series.markerStyle.read/v1 / chart.axis.majorGridlinesColor.read/v1: X-O04/10, served only on bridge patchVersion /11 (a /5-/10 runtime degrades each to its own \'UNOBSERVABLE:CAPABILITY_MISSING\', never FAIL); series[].order via chart.series.order.read/v1: X-O05/1 LIVE WORKS_PERSISTED_READABLE, served only on bridge patchVersion /12 (a /5-/11 runtime degrades to \'UNOBSERVABLE:CAPABILITY_MISSING\'); chart-level gapOverlap (bar-typed charts only, named reason on every other type) via chart.bar.gapOverlap.read/v1: X-O05/2, LIVE re-measured internal-field read-after-reopen, served only on bridge patchVersion /12; series[].markerSymbol+size (scatter+lineNormal only, named reason \'chart-type-not-in-scope:<type>\' on every other type) via chart.series.markerSymbol.read/v1, and series[].lineStyle dash+smooth (bar+lineNormal only, same named-scope convention) via chart.series.lineStyle.read/v1: GH #139 B /16, LIVE write+session+reopen round trip + a named-fail-closed mechanism-probe fix (a series with no marker object at all now fails closed as \'UNOBSERVABLE:no-marker-object\' rather than a null-shaped ok:true), served only on bridge patchVersion /16 (a /5-/15 runtime degrades each to its own \'UNOBSERVABLE:CAPABILITY_MISSING\'); GH #347 (CH02): the chart-level dataLabels is the chart-type group setting only (the own c:dLbls of a series overrides it, LIVE r2) -- dataLabelsScope names it and dataLabelsEffective summarises ONLY the per-point effectiveLabels (one four-flag state | mixed | UNOBSERVABLE:<reason>), never derived from dataLabels; GH #346: chart/plotArea/title/legend per chart, and series[].style + pointStyles (fill/outline/outlineWidthEmu) per series, via chart.series.style.read/v1, served only on bridge patchVersion /21+ (a /5-/20 runtime degrades the whole styles axis and series[].style to their own named \'UNOBSERVABLE:CAPABILITY_MISSING\', never guessed); pointStyles lists only the points holding their OWN dPt (a point without one inherits the series style and is not listed). On patchVersion /27+ (GH #346 AUTO-REPAIR, documentserver-patches/9.3.5.0/euro-office-bridge-v1/rev27-candidate) a dPt idx stored more than once answers effective:{brush,pen} (the renderer\'s own first-document-order-match-wins entry) plus duplicated:{count,order}, replacing the pre-/27 refusal; on patchVersion /20-/26 that same duplicate shape is still the named gap \'UNOBSERVABLE:BRIDGE:datapoint-ambiguous\', never a guessed value' },
  // GH #140 U2 (#141 roadmap GO): PARTIAL -> ACCEPTED -- its own dedicated projection (name-decision
  // docs/GH140-PIVOT-CONTRACT.md, internal tracker decision: a SEPARATE
  // operation, NOT a read_charts.pivots[] widening, so no existing client's string-list shape changes).
  // Projects inventory.cjs's ALREADY-COMPUTED objects axis (pivot-source.cjs withProvenPivots(), the
  // SAME content-proven source create_pivot/refresh_pivot's own gate() has used internally since M7-H
  // -- this unit adds NO new reader, only a product-surface consumer of an existing one, the SAME
  // convention read_runs (X-F04) and read_charts's effectiveLabels already used). name + source
  // (public when readable, else content-proven by pivot-source.cjs's provenSource(): layout + cached
  // body match the named range's own sums, and no OTHER sheet reproduces it -- never a bare
  // sheet-name match); table/layout ride along ONLY when the public source succeeded (an
  // UNOBSERVABLE source carries neither -- NAMED, not guessed, docs/GH140-PIVOT-CONTRACT.md T2/T3).
  // A sheet whose pivots axis itself is unreadable is its OWN named reason, never an empty list
  // standing in for "not read" (the same rule pivot-source.cjs's module comment already states for
  // create_pivot's consumers). An omitted `sheet` reads every sheet's pivots (the SAME '*' convention
  // read_charts/read_drawings already use).
  read_pivots: { status: STATUS.ACCEPTED, args: { sheet: SHEET }, optional: ['sheet'],
    evidence: 'name + content-proven source via pivot-source.cjs provenSource()/withProvenPivots(): M7-H ACCEPTANCE PASS 6/6 (2026-10-04), X-O10 LIVE re-confirmed 2026-10-16 (internal tracker); table/layout ride along only on a publicly-readable source (named absent otherwise, GH #140 U1 finding); a pivots-axis gap is its own named reason, never an empty list; large-workbook limit: pivot-source.cjs MAX_SOURCE_CELLS=10000 on the content-proof path (the SAME ceiling create_pivot/refresh_pivot already enforce); GH #302 G2: a richer pivot is listed with its row / column / page field names, the Values pseudo-field as a position (its GetIndex is -1 -- the only getter that answers on it), every data field with its function and the style name, session + reopen (docs/evidence/gh302-g2-pivot-read-probe-20261026.json); an unproven source is that pivot\'s own named `source`, the write guards\' pivots axis is unchanged' },
  read_drawings: { status: STATUS.ACCEPTED, args: { sheet: SHEET }, optional: ['sheet'],
    evidence: 'parent/kind/name/pos/width/height/rotation/flip: M7 S2b LIVE-measured PUBLIC getters, a stable workbook-wide identity + L3 preservation multiset (docs/evidence/M7-S2B-DRAWING-PROBE.md); a shape\'s stroke width PUBLIC-readable session+reopen (X-O08-7); a shape\'s text via drawing.text.read/v1 (B14/B16); a shape\'s fill/line colour via drawing.fillLineColor.read/v1 (X-O08, bridge /14) -- degrades to its own named \'UNOBSERVABLE:CAPABILITY_MISSING\' on bridge /5-/13, never guessed. PARTIAL -> ACCEPTED: the X-O09 evidence this status previously carried alone is a single, NARROW, non-cumulative 1-EMU image-height normalization on the first product re-save (docs/evidence/xlsx-xo09-product-preservation-20261012.json) -- a preservation nuance scoped to the image height field specifically, unrelated to parent/kind/name/pos/fill/line (same precedent as read_pivots\'s own M7-H note). GH #302/#325 (G1): a chart or shape whose public size getters read an exact 0 x 0 after a reopen (the stored anchor is right, docs/GH302-PIVOT-CHART-DRAWING-LIVE-MATRIX-20261025.md rows C-03/D-02) now degrades width/height to \'UNOBSERVABLE:size-zero-after-reopen\' on this projection -- never the unproven 0.' },
  read_conditional_formats: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE },
    evidence: 'range-level CF reader, the MIRROR of the add_conditional_format rule schema: L-08 unit 1 LIVE l08-r1 (driver and public getters read all 56 writable rows, in-session and after reopen); a rule type / value the writer cannot create is NAMED (type unsupported, unrepresentable), never returned as a value; "No Fill" normalized to null in one place; rendered effect X-O02 NOT_MEASURED' },
  // GH #363 2nd unit (docs/GH363-CF-EFFECTIVE-READBACK-MEASUREMENT-20261105.md "2. egyseg", LIVE
  // measured): answers what read_conditional_formats explicitly cannot -- the per-cell CF-EVALUATED
  // fill, not the rule. Bounded to 200 cells (checkEffectiveFillBound, STRICTER than read_range's
  // general MAX_READ_CELLS), since each cell costs its own engine call inside the Bridge handler.
  read_effective_fill: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE },
    evidence: 'per-cell CF-evaluated fill (hex), through the DS Bridge candidate sheet.cells.compiledStyle.read/v1 (documentserver-patches/9.3.5.0/euro-office-bridge-v1/rev28-table-autofilter-criteria-candidate/, NOT installed anywhere) -- getCompiledStyle(row, col) -> getFill() -> getColor()/getSolidFill(), LIVE measured: a firing cell reads the rule\'s own fill (16711680 == #FF0000), a non-firing cell reads null (docs/evidence/gh363-cf-effective-readback-live-20261105/internal-route-probe-v2-measured.json); a pre-/28 runtime degrades the whole axis to its own named \'UNOBSERVABLE:CAPABILITY_MISSING\', never a guessed value; ONLY the fill is read -- every other compiled-style field (font, border, number format, ...) is NOT_MEASURED by this capability; one measured pair, one rule type (cellValue greater, solid fill) -- other CF kinds (colour scale, data bar, icon set, font colour) are untested' },
  read_layout: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE },
    evidence: 'column width / row height / hidden, the MIRROR of the layout_range write schema: L-09 unit 1 (the driver reads them through the public GetEntireColumn / GetEntireRow getters, W4b LIVE; a hidden column / row, an unset row height and any out-of-schema value are NAMED, never a number)' },
  read_freeze_panes: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'frozen rows / columns of the sheet, the MIRROR of freeze_panes: L-10 (the sheet\'s OWN pane through the DS Bridge sheet.freezeState.read/v1, W4b2 + B06); a split / unknown pane or a bridge gap is NAMED, never "not frozen"' },
  // GH #133: every sheet's visibility and the workbook's active sheet. No new driver reader: the sheetVisibility axis (the public ApiWorksheet.GetVisible(), boolean) and the active-sheet name
  // (the public Api.GetActiveSheet().GetName(), carried by the panes block) already exist and ride the tiered path. The getter is boolean: visible | hidden, a very-hidden sheet is not told apart (not measured).
  // GH #365 2nd unit: the veryHidden/hidden distinction is NOT
  // recoverable at all -- not even from the saved file's own bytes, since the engine itself demotes a veryHidden sheet's stored state to
  // plain hidden on the FIRST save after loading (GetVisible() already reads false for both BEFORE that save too). Every 'hidden' entry
  // therefore carries a named `visibilityDetail` limit (sheet-state-read.cjs's own HIDDEN_VS_VERYHIDDEN_DETAIL) -- 'visibility' itself stays
  // 'hidden', unchanged, so the common case is byte-identical; a 'visible' entry gets no new field.
  read_sheet_state: { status: STATUS.ACCEPTED, args: {},
    evidence: 'sheet visibility (visible | hidden, public ApiWorksheet.GetVisible()) + the active sheet (public Api.GetActiveSheet().GetName()), a field-select over the existing X-L10 sheetVisibility axis and the panes block: GH #133; a gap is NAMED per sheet / for the active sheet, never "visible"; no WRITE intent changes either (a hidden sheet refuses a freeze, X-L10). GH #365: a "hidden" sheet may actually be Excel\'s veryHidden -- GetVisible() cannot tell them apart, and the distinction is NOT recoverable even from the saved file (the engine demotes veryHidden to hidden on the first save after loading); every "hidden" entry carries visibilityDetail: "UNOBSERVABLE:hidden-vs-veryhidden-not-distinguished" naming this limit' },
  read_page_setup: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'page layout (orientation, gridlines, headings, margins mm) + print settings (fit, scale, paper, header / footer codes, manual page breaks, first page number, centering), the MIRROR of set_page_layout and the set_print_* intents: L-10b LIVE on a PRE-SEEDED fixture (the sheet is set up in the OOXML, not by the product writers, which are not released); the page half (public getters) and the print half (sheet.printSettings.read/v1) fail independently; print area / titles are defined names and NOT in this read' },
  read_filter: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'AutoFilter range + per-field criteria, the MIRROR of filter_range (value | values | and): L-10b LIVE on a PRE-SEEDED fixture (public AutoFilter getters + sheet.autoFilter.fieldIdentity.read/v1); criteria the writer cannot create are NAMED (NO_WRITE_PATH); GH #344/#345 (LIVE r2): a colour filter is named by kind with colour null (COLOR_NOT_PUBLIC), an empty value list is the ambiguous state (AMBIGUOUS_EMPTY_LIST); hidden rows are not read; GH #361 (LIVE, docs/evidence/gh361-table-autofilter-live-20261104/): this reader is SHEET-LEVEL ONLY and never sees a Table\'s own AutoFilter at all (range stays null even when read_tables.autoFilter is true) -- a Table\'s own filter criteria have no reader anywhere in this product today (read_tables.autoFilterCriteria names that gap)' },
  // GH #300 K1: the cell comments of one sheet, the READ half of the #300 comment family (K2 add_comment is its write).
  read_comments: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'every comment of the sheet through the PUBLIC ApiComment getters (text / author / userId / timeUtc / resolved + replies), the anchor cell found by a bounded per-cell GetComment scan (ApiComment has no address getter; the used range does not reach a comment-only cell) reconciled against ws.GetComments() -- an unreconciled scan names the sheet, never a partial list; no id (GetId is not stable across a reopen); K1 LIVE probes on DS 9.3.5: editor-made comments session + reopen, and a PRE-SEEDED Excel-shaped workbook (legacy notes, threaded comments with persons / dT / a reply / done) -- docs/evidence/gh300-k1-comments-probe-20261026.json, docs/GH300-K1-XLSX-READ-COMMENTS-DECISION.md' },
  // GH #298 D (owner decision, path A, order A: read_tables before read_hyperlinks): every Excel Table of one
  // sheet through the DS Bridge sheet.tables.read/v1 (B/18) -- served only on patchVersion /18; a /16 or /17
  // runtime correctly degrades the axis to CAPABILITY_MISSING, never a guessed value.
  read_tables: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'name/ref($-stripped)/headerRow/totalsRow/columns/style/autoFilter(presence-only) through sheet.tables.read/v1, document order: documentserver-patches/9.3.5.0/euro-office-bridge-v1/rev18-candidate (GH #300 L1 / #298 D, an offline-tested candidate, docs/DS-9.3.5-BRIDGE18-HYPERLINKS-TABLES-READ.md), NOT installed anywhere; a /16 or /17 runtime degrades the whole axis to its own named CAPABILITY_MISSING, never a guessed value; no range/filter detail of autoFilter is read (out of this capability\'s scope) -- GH #361: when autoFilter is true this is named explicitly as `autoFilterCriteria: \'UNOBSERVABLE:table-autofilter-criteria-not-read\'` (tables-read.cjs projectTablesRead), not left for the caller to assume the presence flag is the whole story' },
  // GH #300 L1 (owner decision, path A, order A: after read_tables): every hyperlink of one sheet through the
  // DS Bridge sheet.hyperlinks.read/v1 (B/18) -- the same candidate and the same runtime-gating as read_tables.
  read_hyperlinks: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'ref($-stripped)/address/location/tooltip/kind(external|internal|unknown:<n>) through sheet.hyperlinks.read/v1, row-then-column order: documentserver-patches/9.3.5.0/euro-office-bridge-v1/rev18-candidate (GH #300 L1 / #298 D, an offline-tested candidate, docs/DS-9.3.5-BRIDGE18-HYPERLINKS-TABLES-READ.md), NOT installed anywhere; a /16 or /17 runtime degrades the whole axis to its own named CAPABILITY_MISSING, never a guessed value; the displayed cell text is NOT part of this read (read_range covers that)' },
  // GH #338-#342: the protection of one sheet (and, with a range, the locked / hidden state of its non-empty cells) through the DS Bridge
  // sheet.protection.read/v1 (/17+, the #326 guard's own read) -- the READ mirror of protect_sheet / unprotect_sheet / set_cell_protection.
  read_protection: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE }, optional: ['range'],
    evidence: 'protected / the 15 forbids flags / cells.unlocked + cells.hidden over the non-empty cells of a range, through sheet.protection.read/v1 (docs/DS-9.3.5-BRIDGE17-PROTECTION-READ.md, LIVE production 2026-10-25); no credential field is ever read; the write mirror is LIVE-proven on Bridge /22 (docs/DS-9.3.5-BRIDGE22-SHEET-PROTECTION-WRITE-DESIGN.md, gate G1)' },
  read_print_area: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'the sheet-level Print_Area, the MIRROR of set_print_area / clear_print_area (names.cjs): GH #134 P1, a field-select over the driver\'s defined-names read (DS Bridge workbook.definedNames.read/v1, the same read set_print_area is verified with); one rectangle -> range, two or more -> areas in the stored order; no print area -> set false; a shape the writer has no word for (a whole column / row, a part on another sheet) or a names gap is NAMED, never a value' },
  read_defined_names: { status: STATUS.ACCEPTED, args: {},
    evidence: 'every defined name the driver reads (DS Bridge workbook.definedNames.read/v1, the read read_print_area and the names family use), each the MIRROR of a set_defined_name step: name, refersTo with its =, scope only for a sheet-level name; Print_Area / Print_Titles carry builtIn, Print_Titles also titles { columns, rows } (the set_print_titles shape) or a NAMED shape gap; hidden and _xlnm-named names are not read (the driver filter); a names gap or more than 500 names is NAMED, never a list. GH #134 P2, LIVE on a PRE-SEEDED fixture' },
  // GH #137 U1 (#141 roadmap GO, "productize BOTH sides together"): the product READ mirror of format_run
  // (src/adapters/xlsx/families/format-run.cjs), released BEFORE format_run's own WRITE (#137's own stated order).
  // The family's own run-map build: GetCharacters(i,1).GetFont() per character, merging consecutive identical
  // font-tuples (bold/italic/name/size/color -- color the public GetRGB() integer, the SAME convention the
  // read_range font.color field already uses). Bounded by the family's RUN_MAP_CHAR_CEILING (1024 chars,
  // GH #364 LIVE timing measurement raised this from the prior TEMPORARY 256) -- a longer text is named
  // 'UNOBSERVABLE:text-too-long', never a guessed/truncated run list; an
  // empty cell is named 'UNOBSERVABLE:empty-cell'; a missing sheet 'UNOBSERVABLE:sheet-missing'. A non-text
  // (e.g. number) cell is NOT a gap -- the driver reads its stringified value like any other text, one run
  // covering the whole string.
  read_runs: { status: STATUS.ACCEPTED, args: { sheet: SHEET, cell: CELL },
    evidence: 'per-run (character start/length) font reader inside one cell, the MIRROR of format_run: X-F04 (format-run.cjs design doc docs/XF04-RUN-FONT-DESIGN-20261007.md, OWNER-APPROVED); the SAME run-map xlsx-driver.cjs readQuery already builds for format_run\'s own L1/L3 (runCells -> runReads, sheet!cell keyed) -- no new driver code, only a new product-surface consumer of an existing reader' },
  // GH #343 (F01): the array formulas of one range, the READ mirror of write_array_formula: anchor / ref / formula / type 'array'.
  // PUBLIC GetFormulaArray + GetFormula per cell (the LIVE-measured membership rule, array-formula.cjs) over the range PLUS a
  // one-cell ring; the extent is proven only when the block's ring holds no member of its formula -- an array crossing the
  // requested range is a NAMED state (extent 'crosses-the-requested-range', no ref invented), not a guess.
  read_array_formulas: { status: STATUS.ACCEPTED, args: { sheet: SHEET, range: RANGE },
    evidence: 'anchor/ref/formula/type over the requested range + a one-cell ring through the public GetFormulaArray + GetFormula (membership and extent rule LIVE-measured: docs/evidence/gh301-d4-array-formula-probe-20261025.json and -live-): GH #343, families/array-formula-read.cjs' },
  // GH #356/#357: the rendered print page count of one sheet (docs/GH357-READ-PRINT-RENDERING-CONTRACT-DESIGN-20261031.md) through
  // the Bridge /23 sheet.printPageCount.read/v1 (/16../22: UNOBSERVABLE:CAPABILITY_MISSING, never a number).
  read_print_rendering: { status: STATUS.ACCEPTED, args: { sheet: SHEET },
    evidence: 'the editor\'s own calcPagesPrint count of one sheet under its stored print settings, the live model never written (clone + History off): Bridge /23 gate G1 LIVE PASS on the disposable DS (FIT 1, NOFIT 9, EMPTY 0, HIDDEN named sheet-hidden, 0 History points, the fit scale and the stored pageSetup unchanged; docs/evidence/gh356-gh357-bridge23-live-20261101/g1-r1.json); parity with the editor\'s File > Print count LIVE (fit 1 = 1, no-fit 9 = 9, defined print area 1 = 1: docs/evidence/gh356-gh357-file-print-parity-live-7-20261103.json); defined print area + the engine page cap (capped above 1500 pages) LIVE (docs/evidence/gh356-gh357-print-area-cap-live-3-20261103.json); a hidden sheet is a named refusal (pages null + UNOBSERVABLE:BRIDGE:sheet-hidden), never 0, by owner decision (GH #356/#357)' },
});

function checkRange(range) {
  if (range === undefined) return null;
  const g = parseRange(range);
  if (!g) return refuse('INVALID_ARGS', 'range must be an A1 range');
  const { MAX_READ_CELLS } = require('../drivers/eurooffice/xlsx-driver.cjs'); // R2: read only when a range is checked
  return (g.c2 - g.c1 + 1) * (g.r2 - g.r1 + 1) > MAX_READ_CELLS ? refuse('LIMIT', `range larger than ${MAX_READ_CELLS} cells`) : null;
}

// GH #137 U1: `cell` must parse to EXACTLY one A1 cell, not a range (the CELL schema pattern already rules out
// the colon form; this catches a malformed single cell, e.g. a column/row out of bounds, the same way
// checkRange does for `range`).
function checkCell(cell) {
  if (cell === undefined) return null;
  const g = parseRange(cell);
  if (!g || g.count !== 1) return refuse('INVALID_ARGS', 'cell must be a single A1 cell, not a range');
  return null;
}

// GH #363 2nd unit: read_effective_fill's own, STRICTER bound -- each cell costs its own engine call
// inside the Bridge handler (checkRange's general MAX_READ_CELLS=45000 would be far too permissive here).
// Only applies to this one operation; checkRange has already refused an unparseable range by this point.
const EFFECTIVE_FILL_MAX_CELLS = 200;
function checkEffectiveFillBound(args) {
  if (args.operation !== 'read_effective_fill' || args.range === undefined) return null;
  const g = parseRange(args.range);
  if (!g) return null;
  return g.count > EFFECTIVE_FILL_MAX_CELLS ? refuse('LIMIT', `read_effective_fill range larger than ${EFFECTIVE_FILL_MAX_CELLS} cells (got ${g.count})`) : null;
}

/** validateReadRequest's XLSX stages, after the shared ones (the original stage order). */
const argStages = args => [() => checkRange(args.range), () => checkEffectiveFillBound(args), () => checkCell(args.cell)];

module.exports = { OPERATIONS, argStages, checkRange, checkCell, checkEffectiveFillBound, EFFECTIVE_FILL_MAX_CELLS };
