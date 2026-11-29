'use strict';
// Runtime WRITE allowlist: independent of the accepted release-gate list.
const XLSX_WRITE_ALLOWLIST = Object.freeze(['write_range', 'insert_rows', 'delete_rows', 'rename_sheet', 'unmerge_range', 'set_chart_title', 'format_range',
  'merge_range', 'sort_range', 'add_conditional_format', 'set_print_area', 'layout_range',
  'freeze_panes', 'unfreeze_panes', 'set_validation', 'clear_validation', 'delete_conditional_format',
  'clear_filter', 'clear_print_area', 'create_sheet', 'rename_chart', 'set_chart_axis_title', 'clear_range', 'set_chart_style',
  'insert_columns', 'delete_columns',
  'delete_sheet', 'move_sheet',
  'set_chart', 'set_chart_legend',
  'copy_range', 'copy_chart',
  'copy_sheet', 'move_range',
  'delete_chart',
  // L-11/2 (owner decision "A", internal tracker): + filter_range -- for SMALL workbooks only. Released for the shape the
  // family measured (B-D06: ONE field, ONE criteria set: value | two values | two numeric comparisons) with its own X-L05 gate (a manually hidden
  // data row and no active filter -> refused before the write, xlsx-filter-would-unhide-manual-rows). The LARGE-book refusal is UNCHANGED (the owner rule,
  // internal tracker): filter_range is not in the adapter's TIERED_INTENTS and has no bounded variant, so above the read bound it stays refused
  // (IMPLEMENTATION_LIMIT:family-not-migrated-to-the-tiered-observation) -- this entry does not loosen that.
  'filter_range',
  // GH #138 U1 (owner GO, the answer to the #141 roadmap question: "Mindegyik mehet, minden fogyjon el"): + set_defined_name / delete_defined_name --
  // the names family's measured shapes (M6 wave 6, M7 R16): an ABSOLUTE refersTo, workbook level or `scope: '<sheet>'`; a re-point of an existing
  // name, a delete of a name in use, the reserved print names and a name already in another scope stay refused (names.cjs). Both are TIERED_INTENTS,
  // so the large-book path is the tiered observation, not a refusal. The READ mirror is read_defined_names (GH #134 P2).
  'set_defined_name', 'delete_defined_name',
  // L-18/1 (internal tracker): + delete_cells -- a block-shift ('up'|'left') of a sub-range, released for the LIVE-measured
  // scope (the probe's 5 rounds, docs/L18-DELETE-CELLS-SHIFT-PLAN.md): SCOPED to the block's own band, a reference INTO the
  // block correctly #REF!s, a shift-path reference correctly re-points (bare same-sheet cell references only -- any other
  // formula shape, any name/rule/chart/pivot/AutoFilter reaching the sheet, and a merge the block only PARTIALLY covers are
  // refused named, PRE_DISPATCH, blanket -- none of those has a measurement of its own yet, unlike `structure`'s per-cut
  // allowances). Retry safety reuses `structure`'s OWN LIVE-proven anchor mechanism, scoped to the block's band -- never a
  // second shift on an unprovable retry. Large workbooks: not in TIERED_INTENTS, same generic large-book refusal as
  // filter_range (not a guard this family writes itself).
  'delete_cells',
  // GH #138 U2 (same roadmap GO): + set_print_titles / clear_print_titles -- the names family's planPrint() (M7 F Q1/Q2/Q4/Q5, M7 X-P03): a
  // sheet-level Print_Titles name, at least one of rows ('n:m') / columns ('A:B') for the set; the reserved-name and another-scope rules
  // (names.cjs) apply unchanged. UNLIKE set_defined_name/delete_defined_name, these are NOT in TIERED_INTENTS -- the large-book path stays the
  // NAMED refusal (IMPLEMENTATION_LIMIT:family-not-migrated-to-the-tiered-observation), this entry does not loosen that. The READ mirror is
  // read_defined_names's own `titles` projection on the Print_Titles entry (GH #134 P2, defined-names-read.cjs).
  'set_print_titles', 'clear_print_titles',
  // GH #138 U3 (same roadmap GO): + set_page_layout -- the page family's PUBLIC setters (orientation, print gridlines / headings, margins in
  // millimetres, cap 200 mm); the READ mirror is read_page_setup's page half (L-10b). The rest of the print family (fit / scale / paper /
  // header-footer / breaks / first page / centering) stays out: its write path is the direct-internal boundary B10.
  'set_page_layout',
  // GH #139 U2 (same #141 roadmap GO as GH #138; the GH #139 U1 property matrix's own C16 gap, docs/
  // GH139-CHART-DRAWING-SYMMETRY-MATRIX.md): + move_chart -- the charts family's position intent
  // (X-O06-6, already adapter-complete and LIVE-measured: docs/evidence/x-o06-move-chart-live-rebased-
  // PASS-20261012.json), only not yet wired on this product surface. Cell-aligned only (at: { col, row },
  // offset always 0 at this boundary -- charts.cjs's own atProblem()); the READ mirror is read_drawings's
  // own pos fields on the chart kind (GH #139 U1 matrix row C16: chartReads carries NO position, only
  // drawings.observe() does). Like every other chart intent here, NOT in TIERED_INTENTS -- the large-book
  // path stays the NAMED refusal (IMPLEMENTATION_LIMIT:family-not-migrated-to-the-tiered-observation).
  'move_chart',
  // GH #139 U3 (same #141 roadmap GO): + insert_shape / insert_image -- the drawings-insert family's v1 scope
  // (X-O08, drawings-insert.cjs), already adapter-complete and LIVE-measured: docs/evidence/
  // xlsx-x-o08-drawings-insert-live-rebased-PASS-20261012.json. insert_shape: geometry 'rect' only, fill
  // '#RRGGBB' required, an OPTIONAL stroke { width, color } (v2, X-O08-7 LIVE r3 -- WIDTH is the measured
  // READABLE axis, COLOUR is WRITE_ONLY, named in the receipt via the family's own COLOUR_NOT_PROVEN(_WITH_STROKE)
  // -- the SAME notProven vocabulary format.cjs's X-N01b scope already uses). insert_image: PNG data URI only
  // (a http(s):// URL is refused at plan time, never fetched -- outside the measured/approved egress path); the
  // `source` field carries a schema-layer maxLength (1,400,000 chars, a safety margin over the 1,398,126-char
  // exact cap for a 1 MiB PNG with the 'data:image/png;base64,' prefix -- an MCP message is not unbounded, and
  // no LIVE round measured anything near that size). Cell-aligned only (at: { col, row }, offset always 0 at
  // this boundary); size is accepted and written but NEVER an exact-match condition (the family's own ±1 EMU
  // drift measurement, X-O08-3/4). Not in TIERED_INTENTS, not SOLE_STEP -- the drawing claims its name via
  // selector.claims, the SAME composition mechanism charts.cjs already uses, not a cell footprint.
  'insert_shape', 'insert_image',
  // GH #137 U2 (same #141 roadmap GO as #138/#139; "productize BOTH sides together" -- the READ mirror,
  // read_runs, released first in U1): + format_run -- the format-run.cjs family's own 5-axis per-run font
  // write inside one cell (X-F04, already adapter-complete and LIVE-measured: the family's own L1 run-map +
  // L3 control, RUN_MAP_CHAR_CEILING -- GH #364's LIVE timing measurement raised this from the prior
  // TEMPORARY 256 to 1024 chars (docs/GH364-RUN-FORMAT-CHAR-CEILING-SOURCE-CONTRACT-20261105.md).
  // Scope is EXACTLY the 5 measured axes (bold, italic, name, size, color);
  // X-F05's whole-cell effects (underline, strikeout, subscript, superscript) are format_range's own,
  // unrelated capability and stay out. Already in TIERED_INTENTS (adapter.cjs, pre-existing -- this release
  // does not add it there); not SOLE_STEP (a single-cell write, the same class as write_range on one cell).
  'format_run',
  // GH #138 U4 (same #141 roadmap GO as GH #138/#139; completes the print family -- U3's set_page_layout entry
  // explicitly left the rest of print.cjs out): + the remaining 8 print.cjs intents (fit, header/footer text,
  // manual page breaks, first page number, print centering, scale, paper size, header/footer flags). All 8 are
  // already adapter-complete and LIVE-measured (print.cjs's own header comment cites the W8b/M7-F2 probes); the
  // write path is the B10-WRITE DS Bridge sheet.printSettings.write/v1 (/7+, XLSX_B10_BRIDGE_WRITE_RUNTIME_IDS).
  // The READ mirror is read_page_setup's `print` field (fit/scale/paper/header-footer codes/manual breaks/first
  // page/centering, L-10b LIVE) -- already released, this entry only wires the WRITE side onto it. Each schema
  // mirrors the family's own plan() shape; every cross-field correlation this minimal schema cannot state (the
  // axis<->at type for set_page_break, exactly-one-of for set_print_centering, the paper-size table, the
  // slot/flag enums) is re-checked by the family's own plan() and refused named, before dispatch.
  'set_print_fit', 'set_header_footer', 'set_page_break', 'set_first_page_number', 'set_print_centering',
  'set_print_scale', 'set_paper_size', 'set_header_footer_flag',
  // GH #140 U4 (owner GO, the #141 roadmap): + refresh_pivot -- the pivot family's measured SetSource + RefreshTable path (M7 P3): the caller NAMES the new source
  // (pivot / sourceSheet / sourceRange), the old source is never inferred. The family's refusals pass through NAMED (a missing / ambiguous pivot, a header row that is not
  // the pivot's field list, a grown table extent that is not empty). The READ mirror is read_pivots (GH #140 U2); create_pivot is a separate release unit.
  'refresh_pivot',
  // GH #140 U3 (same #141 roadmap GO as GH #137/#138/#139; docs/GH140-PIVOT-CONTRACT.md section 4): + create_pivot --
  // the pivots family's measured shape (M7-H, already adapter-complete and LIVE-measured: docs/evidence/
  // M7-H-ACCEPTANCE.md PASS 6/6, census row create_pivot PRODUCT_RELEASE_CLASS=ACCEPTED_WRITE), only not yet
  // wired on this product surface. FIELDS (pivots.cjs FIELDS, minus intent/id): name/sheet/range/rows/columns/
  // sum/pivotSheet/at. The READ mirror is read_pivots (GH #140 U2, already released).
  'create_pivot',
  // GH #301 D4 (standing EURO-MCP GO 2026-10-15): + write_array_formula -- the public SetFormulaArray over an EMPTY area
  // (2..100 cells), array-formula.cjs. The LIVE design probe (docs/evidence/gh301-d4-array-formula-probe-20261025.json)
  // measured SetFormulaArray silently overwriting values and silently building OVERLAPPING arrays, so the area must be
  // empty and no cell of it or of its one-cell ring may already be an array member (refused named, PRE_DISPATCH); L1
  // proves the extent the same way. The only step of its task; not in TIERED_INTENTS (the generic large-book refusal).
  'write_array_formula',
  // GH #300 K2 (owner GO 2026-10-26, author rule A): + add_comment -- one comment on one cell (comments.cjs). The author
  // is the AUTHENTICATED session user (the signed editor config's user: uid + display name), added by the driver, never a
  // step field; no reliable identity -> not dispatched. A commented cell is refused (a second AddComment is a silent
  // no-op, K1/K2 LIVE probes); L1 is read_comments' own read. The only step of its task.
  'add_comment',
  // GH #348 / #349 (standing EURO-MCP GO): + edit_comment (public ApiComment.SetText) and delete_comment (public ApiComment.Delete) on
  // a comment loaded from a saved file (comments.cjs; LIVE design probe docs/evidence/gh348-probe-live-20261030.json). Only the SESSION
  // user's own comment (uid = the session uid) is edited / deleted -- another author's is refused before the write, named
  // (xlsx-comment-foreign-author); a delete on a cell with no comment is SATISFIED (the stale-handle Delete returns true, so a retry
  // is decided from the fresh read). Each is the only step of its task.
  'edit_comment',
  'delete_comment',
  // GH #350 / #351 (standing EURO-MCP GO): + reply_to_comment (public ApiComment.AddReply, the SESSION author) and set_comment_resolved
  // (public ApiComment.SetSolved) (comments.cjs; LIVE design probe docs/evidence/gh350-gh351-probe-live-20261030.json). A retry is decided
  // from the fresh read (a same-text reply by the session user / the flag already at the target -> SATISFIED, named). Each the only step.
  'reply_to_comment',
  'set_comment_resolved',
  // GH #302 G4 (owner GO 2026-10-26 block 2): + set_shape_text, and insert_shape's optional `text` -- the public
  // GetContent() paragraph write (shape-text.cjs; LIVE design probe docs/evidence/gh302-g4-shape-text-probe-20261026.json),
  // verified by read_drawings' text (drawing.text.read/v1)
  'set_shape_text',
  // GH #433 U2 (the review decision on this card's own U1/U1 v2 run-level findings): + replace_shape_text --
  // a PARTIAL, formatting-preserving find/replace on a shape's text (shape-text-replace.cjs), run.ClearContent()+
  // run.AddText() on the SAME run, never GetRange; verified the same way, by read_drawings' text
  'replace_shape_text',
  // GH #302 G5 (owner GO 2026-10-26 block 2): + set_chart_point_data_label -- the public SetShowPointDataLabel
  // (chart-point-labels.cjs; LIVE design probe docs/evidence/gh302-g5-point-data-label-probe-20261026.json), verified
  // by read_charts' effectiveLabels (chart.dataLabels.effective.read/v1)
  'set_chart_point_data_label',
  // GH #302 G7 (owner GO 2026-10-26 block 2): + set_shape_rotation -- the public SetRotation (shape-rotation.cjs; LIVE
  // design probe docs/evidence/gh302-g7-shape-rotation-probe-20261026.json), verified by read_drawings' rotation within
  // the one measured 1/60000-degree truncation unit
  'set_shape_rotation',
  // GH #303 R1 (owner GO 2026-10-26 block 2): + set_sheet_visibility -- the public SetVisible (sheet-visibility.cjs; LIVE
  // design probe docs/evidence/gh303-r1-sheet-visibility-probe-20261026.json), verified by read_sheet_state's visibility.
  // The engine hides the LAST visible sheet too (measured), so that refusal is ours (read + dispatch); the only step of
  // its task (two hides each judged on the same pre-task read could leave no visible sheet).
  'set_sheet_visibility',
  // GH #300 L2 (owner decision 2026-10-27, "2: A ... 3: A" -- full READ/WRITE symmetry on top of L1 read_hyperlinks):
  // + set_hyperlink / remove_hyperlink -- hyperlinks-write.cjs's v1 scope: single cell; GH #352 adds the INTERNAL link (location) (address
  // required, a location-only/internal write is refused, named -- never guessed into an untested shape). The public
  // ApiWorksheet.SetHyperlink / ApiRange.ClearHyperlinks, the SAME callCommand path every other write family uses
  // (no DS Bridge WRITE handler needed). An occupied cell with a DIFFERENT hyperlink is refused, named
  // (xlsx-hyperlink-cell-occupied), the same conservative posture as add_comment's own occupied-cell refusal. The
  // READ mirror is read_hyperlinks (L1, already released). LIVE-ACCEPTED: test/live/release-gh300-l2-hyperlink-
  // write-product.live.cjs.
  'set_hyperlink', 'remove_hyperlink',
  // GH #510: + replace_cell_text -- the public ApiRange.Replace on the TEXT cells of one range (replace-text.cjs; LIVE-measured 2026-11-27: asynchronous write,
  // acts on the ACTIVE sheet, rewrites formulas and numbers -- those matches are named refusals), verified by read_range after a named settle.
  'replace_cell_text',
  // GH #298 D (owner decision 2026-10-27, "3: A" -- read_tables first, then create_table): + create_table -- the PUBLIC
  // ApiWorksheet.FormatAsTable through callCommand (tables-write.cjs), verified by read_tables (Bridge /18, released).
  // The engine stores an overlapping table and a table over a merge (GH #298 matrix ST-12), so overlap with a
  // table / pivot, a merge, a single row and a blank / formula / duplicate header are refused before the write, named.
  // LIVE-ACCEPTED: test/live/release-gh298-d-create-table-product.live.cjs.
  'create_table',
  // GH #336 / #337 (standing EURO-MCP GO): + insert_table_rows / delete_table_rows / insert_table_columns / delete_table_columns --
  // the PUBLIC ApiRange.Insert / Delete over the table's FULL width / FULL height (table-structure.cjs; baseline
  // docs/evidence/gh336-gh337-baseline-20261030.json). `at` is the 1-based data row / column INSIDE the table; the retry guard is the table's
  // current size. Refused before the write, named: a structured reference to the table anywhere, a header-less / totals-row table, deleting
  // every data row / column, a formula the delete would break, a merge / table / pivot in the shifted band, a dependent the reader cannot place.
  // Each is the only step of its task.
  'insert_table_rows', 'delete_table_rows', 'insert_table_columns', 'delete_table_columns',
  // GH #332-#335 (standing EURO-MCP GO; Bridge /19 sheet.table.write/v1, owner-approved design docs/DS-9.3.5-BRIDGE19-TABLE-WRITE-DESIGN.md):
  // + set_table_style / set_table_flag / set_table_totals_row / rename_table / resize_table -- ONE property of ONE table per call through
  // the editor's own table actions (table-props.cjs; the public API has no table setter, PUBLIC-FIRST probe). Served ONLY on a /19 runtime:
  // elsewhere the plan is FAIL_CLOSED, named, without a dispatch. Refused before the write, named: rename / resize while a structured
  // reference to the table exists, a header-less table (totals), a totals row with no room or content under the table, a resize that
  // moves the origin / changes the width / overlaps a table / covers data. NOT offered: header row OFF, totals OFF. Each is the only step.
  'set_table_style', 'set_table_flag', 'set_table_totals_row', 'rename_table', 'resize_table',
  // GH #354/#355 (Bridge /21): the print LAYOUT intents -- sheet.printSettings.write/v2, /21 only (print.B26_BRIDGE_WRITE_RUNTIMES);
  // the READ mirror is read_page_setup's print.headerMargin / footerMargin / pageOrder (sheet.printSettings.read/v2)
  'set_header_footer_margin', 'set_page_order',
  // GH #338-#342 (Bridge /22, standing EURO-MCP GO; design docs/DS-9.3.5-BRIDGE22-SHEET-PROTECTION-WRITE-DESIGN.md): PASSWORDLESS
  // protect_sheet (forbids = the exact mirror of the protection read) / unprotect_sheet, and set_cell_protection (xf locked / hidden of a
  // range of an UNPROTECTED sheet) -- /22 only (protection-write.B27_BRIDGE_WRITE_RUNTIMES); a credential-protected sheet is refused, never
  // changed. Each is the only step of its task.
  'protect_sheet', 'unprotect_sheet', 'set_cell_protection',
  // GH #338-#342 remainder (Bridge /24, standing EURO-MCP GO; design docs/DS-9.3.5-BRIDGE24-WORKBOOK-PROTECTION-DESIGN.md
  // "W3"): PASSWORDLESS workbook-level structure lock on/off -- /24 only (workbook-protection-write.B28_BRIDGE_WRITE_RUNTIMES).
  // unprotect_workbook on a currently locked workbook is refused credential-unobservable, never changed. Each is the
  // only step of its task.
  'protect_workbook', 'unprotect_workbook',
  // autofilter/3 (internal tracker; LANDED + LIVE PASS on the adapter path, test/live/xlsx-fa7244ac2-autofilter-product.live.cjs):
  // + set_autofilter_range / remove_autofilter -- filter.cjs's two AutoFilter-OBJECT shapes, both the SAME bare
  // SetAutoFilter() call the engine toggles (Q1/Q3 MEASURED). set_autofilter_range applies only when the
  // sheet has no AutoFilter yet (an existing one on the same range with active criteria, or on a different range, is
  // refused named, never silently cleared); remove_autofilter takes the stored <autoFilter> element away entirely
  // (stronger than clear_filter's ShowAllData), SATISFIED as a no-op when none exists. Same sheet/range shape as
  // clear_filter, no criteria fields. Table-backed AutoFilter behaviour stays UNMEASURED, out of this release.
  'set_autofilter_range', 'remove_autofilter']);
module.exports = { XLSX_WRITE_ALLOWLIST };
