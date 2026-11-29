'use strict';

/**
 * The product MCP tool inventory and its exposure gate (owner decision, owner channel 2026-10-08, points 4-5).
 *
 * The inventory is DERIVED from the canonical adapters (the intents they actually route), never copied from the
 * Talk-bridge tool list. Exposure is the EURO-MCP product exposure gate below (owner, owner channel, M10 closure point 12):
 * a capability tool is listed only if it is in the canonical product scope, accepted, behind requester authorization and
 * part of the final regression -- i.e. named in EXPOSED_CAPABILITY_TOOLS AND every release precondition is PASS.
 * There is deliberately no allow-all and no config switch. Exposed: `product_status` (read-only infrastructure, touches
 * no document), since M11.3b.2 the two READ capability tools `xlsx_read` / `docx_read`, and since M11.4b.1 the XLSX WRITE
 * tool `xlsx_execute_task` -- only while the WRITE release gate below holds. GH #228 (RELEASED, owner GO 2026-10-19):
 * + `docx_execute_task`, whose release gate is PER FORMAT (docs/GH228-DOCX-WRITE-RELEASE-GATE-PROPOSAL.md) and whose allowlist is
 * exactly ACCEPTED_DOCX_WRITE_ALLOWLIST; every other routed write capability stays WITHHELD.
 */

// Format adapters are needed only for capability inventory, not MCP exposure.
// Keep the release gate lightweight for CORE and format-specific profiles.

// The capability tools released into the product MCP; adding a name here is a release decision, reviewed in the diff.
// No config switch, no allow-all. M11.3b.2 (owner decision, owner channel 2026-10-10): the two READ tools. M11.4b.1
// (owner decision, owner channel): + the XLSX WRITE tool `xlsx_execute_task`; `docx_execute_task` stays WITHHELD
// (static exact-set guard: test/static/tool-exposure-exact-set-guard.test.cjs).
// GH #228 (RELEASED, owner GO 2026-10-19): + `docx_execute_task`, served only while the DOCX half of the WRITE release gate holds.
// GH #305 (owner decision A, owner channel 2026-10-29: DocBuilder creates, co-editing edits; standing EURO-MCP release GO): + document_create.
// GH #460 U3 (owner GO, standing EURO-MCP release GO): + docx_render_pdf -- a READ-ONLY inspection render, no document mutation.
// GH #456 U3 (standing EURO-MCP release GO): + docx_rendered_objects -- a READ-ONLY pairing of the body elements of a SAVED docx (paragraphs, tables, pictures, drawings) with their page and bounding box in the ROUTE_II render of the same bytes (an optional new local .json).
// GH #457 U3 (standing EURO-MCP release GO): + docx_rendered_lines -- a READ-ONLY report of the RENDERED LINES of a SAVED docx (line breaks, orphan/widow lines of a page split), the text that overflows its container, and the SOURCE of a pagination drift against a reference (an optional new local .json).
// GH #465 U3 (standing EURO-MCP release GO): + docx_reference_map -- a READ-ONLY map from a REFERENCE (a PDF of any producer, or a docx) to the DOCX objects of a SAVED docx: per body element / picture / drawing / header-footer the SOURCE coordinates on the reference, the POST-RENDER coordinates on the render, a named status, and optionally the visual-diff regions located on the objects (an optional new local .json).
// GH #459 U1d (standing EURO-MCP release GO): + docx_effective_fonts -- a READ-ONLY report, per run of a SAVED docx, of the font the document DECLARES (run, character style, paragraph style, document defaults) next to the font the ROUTE_II render ACTUALLY used (family, bold / italic, embedded, size, the true half-point size where recoverable, the line pitch) and the status of the pair (EXACT, SUBSTITUTED:METRIC_COMPATIBLE / FALLBACK / UNMEASURED_PAIR, SPLIT_BY_SCRIPT, named UNOBSERVABLE:<reason>); the substitution table is the measured data of ONE render host (DS 9.3.5) and is echoed; an optional new local .json.
// GH #463 U1c (standing EURO-MCP release GO): + docx_editable_objects -- a READ-ONLY, FACTS-ONLY report on a SAVED docx: the object CENSUS of the stored package (paragraphs with / without text, tables, pictures inline / anchored / behind text / linked, shapes, text boxes, groups, lines, charts with parts and embedded workbooks, content controls, page sizes, tab characters) and, per page of the ROUTE_II render, the word count, every painted raster with its MEASURED coverage of the page (resolved from the render SVG: the DS paints a picture through a pattern, pdfimages and the graphics inventory do not see it) and the NAMED indicators NO_TEXT_LAYER / FULL_PAGE_RASTER / TEXT_LAYER_PRESENT_UNDER_RASTER / PICTURE_ONLY_PAGE_IN_DOCX with the strict `flattening` (INDICATED = no text layer AND a full-page raster | NOT_INDICATED | UNOBSERVABLE:<reason>) -- NO verdict, NO score, NO advice; NOT measured and named: text inside a picture (TEXT_IN_RASTER), a table built without w:tbl (FAKED_TABLE), a picture-filled shape, an unsaved editor state; RENDER_IMAGE_UNEXPLAINED is not reported (it needs the #456 pairing); an optional new local .json.
// GH #452 U3 (standing EURO-MCP release GO): + docx_table_render_geometry -- a READ-ONLY pairing of the tables of a SAVED docx with their place in the render of the same bytes (status, confidence, named flags, per-cell page boxes in PDF points; an optional new local .json).
// GH #438 U3 (standing EURO-MCP release GO): + pdf_chart_semantics -- a READ-ONLY per-page INFERENCE of the charts (marks, the value axis scale, READ values, legend) and flow diagrams (nodes, connectors, arrowheads) of a PDF / saved docx (an optional new local .json).
// GH #437 U3 (standing EURO-MCP release GO): + pdf_table_geometry -- a READ-ONLY per-page INFERENCE of the tables / cells / merges / boundaries of a PDF / saved docx (an optional new local .json).
// GH #436 U3 (standing EURO-MCP release GO): + pdf_graphics_inventory -- a READ-ONLY per-page inventory of the vector paths and images of a PDF / saved docx.
// GH #462 U3 (standing EURO-MCP release GO): + pdf_compare_pages -- a READ-ONLY per-page visual comparison of two PDFs / saved docx (diff PNGs + result.json into a NEW local directory).
// GH #461 / #435 U4 (owner GO, standing EURO-MCP release GO): + pdf_render_pages, pdf_page_geometry -- READ-ONLY views of a reference PDF / a saved docx (local PNG previews; page boxes + text boxes), no document mutation, no PDF editing.
const EXPOSED_CAPABILITY_TOOLS = Object.freeze(['xlsx_read', 'docx_read', 'xlsx_execute_task', 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects']);
// The non-capability release preconditions (owner M10 points 10-11).
//   REQUESTER_AUTHORIZATION: Nextcloud/DS/storage is the access authority, reached with the requester's own credential
//     (owner decision 2026-10-09; M11.1b LIVE: cross-credential IMPOSSIBLE, spoof DENY) -> PASS.
//   CREDENTIAL_PATH: the requester-own broker config route, deployed and LIVE accepted (M11.2) -> PASS.
const RELEASE_PRECONDITIONS = Object.freeze({ REQUESTER_AUTHORIZATION: 'PASS', CREDENTIAL_PATH: 'PASS' });

// The WRITE release gate (owner, owner channel point 3): a WRITE tool is exposed only while the accepted milestones
// are CLOSED and the allowlist the handler enforces for ITS OWN format is EXACTLY the accepted set of that format
// (ACCEPTED_XLSX_WRITE_ALLOWLIST below; ACCEPTED_DOCX_WRITE_ALLOWLIST, GH #228). The gate is PER FORMAT: a widened/narrowed
// allowlist withholds only the WRITE tool of the format it belongs to (fail-closed), never the other format's tool, and it
// never widens release on its own -- both accepted lists only ever widen by an explicit owner decision.
const WRITE_RELEASE_PRECONDITIONS = Object.freeze({ 'M11.4a.1': 'CLOSED', 'M11.4a.2': 'CLOSED', 'M11.4a.3': 'CLOSED' });
// X-N01 (owner decision 2026-10-12: number format is a CAPABILITY routed through the canonical executor
// onto the product surface): + format_range, released with format.numberFormat ONLY (write-tools.cjs
// FORMAT_RANGE_RELEASED_KEYS); every other format key stays refused pre-dispatch behind B05-WRITE
// W1a (owner decision 2026-10-13): + the 5 intents docs/evidence/m11-4a0/census.json classifies
// ACCEPTED_WRITE (all six evidence axes, FAIL_CLOSED included, cited from the M10 regression) -- merge_range,
// sort_range, add_conditional_format, set_print_area, layout_range.
// W1d (owner decision 2026-10-13 -- same widening rule, W1c LIVE fail-closed evidence for the 11 census-PARTIAL
// intents): + 10 more the regenerated census now classifies ACCEPTED_WRITE -- freeze_panes, unfreeze_panes,
// set_validation, clear_validation, delete_conditional_format, clear_filter, clear_print_area, create_sheet,
// rename_chart, set_chart_axis_title. set_chart_legend is the ONE that stays out (write-tools.cjs's own
// XLSX_WRITE_ALLOWLIST comment names why: PRESERVATION_EVIDENCE still NONE_FOUND).
const ACCEPTED_XLSX_WRITE_ALLOWLIST = Object.freeze(['write_range', 'insert_rows', 'delete_rows', 'rename_sheet', 'unmerge_range', 'set_chart_title', 'format_range',
  'merge_range', 'sort_range', 'add_conditional_format', 'set_print_area', 'layout_range',
  'freeze_panes', 'unfreeze_panes', 'set_validation', 'clear_validation', 'delete_conditional_format',
  'clear_filter', 'clear_print_area', 'create_sheet', 'rename_chart', 'set_chart_axis_title',
  // GH #106 (owner decision 2026-10-14): + clear_range, census ACCEPTED_WRITE with the W1e LIVE fail-closed evidence
  'clear_range',
  // X-O04/11 (owner decision "B", internal tracker): + set_chart_style -- NOT a census-ACCEPTED_WRITE widening
  // (write-tools.cjs's own ACCEPTED_XLSX_WRITE_ALLOWLIST comment explains why it carries no census row); the
  // acceptance evidence is the X-O04/10 DS Bridge /11 READ round-trip instead, restricted at the schema/
  // CONSTRAINTS level to the two targets that makes verifiable (marker, gridlines).
  'set_chart_style',
  // L-04 (owner decision 2026-10-14): + insert_columns / delete_columns, the column twins of the released insert_rows / delete_rows
  'insert_columns', 'delete_columns',
  // L-05 (owner decision 2026-10-15): + delete_sheet, census ACCEPTED_WRITE with the L-05 LIVE measurement as its fail-closed evidence
  'delete_sheet',
  // L-05/2 (owner decision 2026-10-15): + move_sheet, census ACCEPTED_WRITE with the L-05 LIVE measurement's named refusals as its fail-closed evidence
  'move_sheet',
  // L-07 (owner decision L-07): + set_chart, set_chart_legend -- census ACCEPTED_WRITE with the L-07 LIVE measurement (docs/evidence/l07-charts-fail-closed-20261015)
  'set_chart', 'set_chart_legend',
  // L-06 (owner decision L-06): + copy_range -- census ACCEPTED_WRITE; the L-06 LIVE measurement (docs/evidence/l06-range-copy-fail-closed-20261015) covers the new write shapes
  'copy_range',
  // X-O07/4b (internal tracker): + copy_chart -- same class as set_chart_style above (no census
  // row; the acceptance evidence is the X-O07/4b offline+LIVE round, restricted to charts.cjs's
  // own v1 scope: type/series/title/legend/axis-titles/position, never the style targets).
  'copy_chart',
  // L-05/3 (owner decision 2026-10-15): + copy_sheet -- the B03 boundary lifted; census ACCEPTED_WRITE (DS Bridge WRITE worksheet.copy/v1)
  'copy_sheet',
  // L-06/b (owner decision, zero 2026-10-15): + move_range -- census ACCEPTED_WRITE, the SAME
  // write shapes L-06's copy_range measurement already covers; the caller NEVER supplies `expect`
  // (range.cjs's classify() builds it server-side, from its own fresh read, directly before
  // dispatch -- no new executor-level mechanism, no second open/read/close session).
  'move_range',
  // X-O07/3 (internal tracker; X-O07/2 LIVE MEASURED and reviewed): + delete_chart -- same
  // non-census release convention as set_chart_style above; the acceptance evidence is the
  // X-O07/2 DS Bridge /13 WRITE round-trip, LIVE measured end-to-end (session + reopen).
  'delete_chart',
  // L-11/2 (owner decision "A", internal tracker): + filter_range -- SMALL workbooks only; the large-book refusal (owner rule, internal tracker) is unchanged.
  'filter_range',
  // GH #138 U1 (owner GO, the answer to the #141 roadmap question: "Mindegyik mehet, minden fogyjon el"): + set_defined_name / delete_defined_name -- the names
  // family's measured shapes; the READ mirror read_defined_names (GH #134 P2) verifies them.
  'set_defined_name', 'delete_defined_name',
  // L-18/1 (internal tracker): + delete_cells -- a block-shift (up|left) of a sub-range, released for the LIVE-measured
  // scope (docs/L18-DELETE-CELLS-SHIFT-PLAN.md): SCOPED to the block's band, a bare same-sheet cell reference into/behind
  // the block resolved correctly (#REF!/re-pointed), a merge fully inside the block deleted with it. Refused named,
  // PRE_DISPATCH: any merge the block only partially covers, any name/rule/chart/pivot/AutoFilter reaching the sheet, any
  // other formula shape -- none of those has a measurement of its own yet. Retry safety: the SAME anchor mechanism
  // insert/delete_rows/columns already use, scoped to the block's band.
  'delete_cells',
  // GH #138 U2 (same roadmap GO): + set_print_titles / clear_print_titles -- the names family's planPrint(); the READ mirror is
  // read_defined_names's own `titles` projection on the Print_Titles entry.
  'set_print_titles', 'clear_print_titles',
  // GH #138 U3 (same roadmap GO): + set_page_layout -- public setters; verified by read_page_setup's page half.
  'set_page_layout',
  // GH #139 U2 (same #141 roadmap GO): + move_chart -- the charts family's position intent (already
  // adapter-complete and LIVE-measured, X-O06-6); the READ mirror is read_drawings's own pos fields.
  'move_chart',
  // GH #139 U3 (same #141 roadmap GO): + insert_shape / insert_image -- the drawings-insert family's v1
  // scope (already adapter-complete and LIVE-measured, X-O08); the READ mirror is read_drawings.
  'insert_shape', 'insert_image',
  // GH #137 U2 (same #141 roadmap GO; READ mirror read_runs released in U1): + format_run -- the
  // format-run.cjs family's 5-axis per-run font write (already adapter-complete and LIVE-measured, X-F04).
  'format_run',
  // GH #138 U4 (same #141 roadmap GO as GH #138/#139): + the remaining 8 print.cjs intents (fit,
  // header/footer text, manual page breaks, first page number, print centering, scale, paper size,
  // header/footer flags) -- same non-census release convention as set_chart_style/copy_chart/delete_chart
  // above; the acceptance evidence is this release's own offline+LIVE round (already adapter-complete and
  // LIVE-measured, print.cjs's W8b/M7-F2 probes). The READ mirror read_page_setup's `print` field was
  // already released; this entry only wires the WRITE side onto it.
  'set_print_fit', 'set_header_footer', 'set_page_break', 'set_first_page_number', 'set_print_centering',
  'set_print_scale', 'set_paper_size', 'set_header_footer_flag',
  // GH #140 U4 (owner GO, the #141 roadmap): + refresh_pivot -- the pivot family's measured SetSource + RefreshTable path; the READ mirror read_pivots (GH #140 U2) verifies it.
  'refresh_pivot',
  // GH #140 U3 (same #141 roadmap GO; docs/GH140-PIVOT-CONTRACT.md section 4): + create_pivot -- census
  // ACCEPTED_WRITE (docs/evidence/m11-4a0/census.json, DIRECT_INTERNAL_DEPENDENCY none), already adapter-complete
  // and LIVE-measured (M7-H, docs/evidence/M7-H-ACCEPTANCE.md PASS 6/6), only not yet wired on this product
  // surface. The READ mirror is read_pivots (GH #140 U2, already released).
  'create_pivot',
  // GH #301 D4 (standing EURO-MCP GO): + write_array_formula -- SetFormulaArray over an EMPTY area whose ring holds no
  // array member (array-formula.cjs; LIVE design probe docs/evidence/gh301-d4-array-formula-probe-20261025.json)
  'write_array_formula',
  // GH #300 K2 (owner GO 2026-10-26, author rule A): + add_comment -- the author is the authenticated session user
  // (comments.cjs; LIVE design probe docs/evidence/gh300-k2-comment-identity-probe-20261026.json)
  'add_comment',
  // GH #348 / #349: + edit_comment / delete_comment -- only the session user's own comment (comments.cjs; LIVE design probe
  // docs/evidence/gh348-probe-live-20261030.json)
  'edit_comment',
  'delete_comment',
  // GH #350 / #351: + reply_to_comment / set_comment_resolved (comments.cjs; LIVE design probe docs/evidence/gh350-gh351-probe-live-20261030.json)
  'reply_to_comment',
  'set_comment_resolved',
  // GH #302 G4: + set_shape_text (and insert_shape's optional text), verified by read_drawings' text
  'set_shape_text',
  // GH #433 U2: + replace_shape_text, verified the same way, by read_drawings' text
  'replace_shape_text',
  // GH #302 G5: + set_chart_point_data_label, verified by read_charts' effectiveLabels
  'set_chart_point_data_label',
  // GH #302 G7: + set_shape_rotation, verified by read_drawings' rotation
  'set_shape_rotation',
  // GH #303 R1: + set_sheet_visibility, verified by read_sheet_state's visibility
  'set_sheet_visibility',
  // GH #300 L2 (owner decision 2026-10-27, "2: A ... 3: A"): + set_hyperlink / remove_hyperlink -- single-cell,
  // external, and (GH #352) internal by `location` (hyperlinks-write.cjs); verified by read_hyperlinks (L1, already released). LIVE-ACCEPTED:
  // test/live/release-gh300-l2-hyperlink-write-product.live.cjs.
  'set_hyperlink', 'remove_hyperlink',
  // GH #510: + replace_cell_text -- find / replace in the TEXT of one range through the public ApiRange.Replace (replace-text.cjs); verified by read_range after a named settle.
  'replace_cell_text',
  // GH #298 D (owner decision 2026-10-27, "3: A"): + create_table -- PUBLIC FormatAsTable, verified by read_tables (Bridge /18).
  // LIVE-ACCEPTED: test/live/release-gh298-d-create-table-product.live.cjs.
  'create_table',
  // GH #336 / #337: + insert_table_rows / delete_table_rows / insert_table_columns / delete_table_columns (table-structure.cjs; baseline
  // docs/evidence/gh336-gh337-baseline-20261030.json)
  'insert_table_rows', 'delete_table_rows', 'insert_table_columns', 'delete_table_columns',
  // GH #332-#335: + set_table_style / set_table_flag / set_table_totals_row / rename_table / resize_table (table-props.cjs; Bridge /19 sheet.table.write/v1)
  'set_table_style', 'set_table_flag', 'set_table_totals_row', 'rename_table', 'resize_table',
  // GH #354/#355 (Bridge /21, owner conditional B; standing EURO-MCP GO): + the two print LAYOUT intents written only
  // through sheet.printSettings.write/v2 (/21 only) and read back through read_page_setup's /21 layout fields
  'set_header_footer_margin', 'set_page_order',
  // GH #338-#342 (Bridge /22, standing EURO-MCP GO): + protect_sheet / unprotect_sheet / set_cell_protection (protection-write.cjs;
  // sheet.protection.write/v1 + sheet.cellProtection.write/v1, /22 only), verified by the sheet.protection.read/v1 axes
  'protect_sheet', 'unprotect_sheet', 'set_cell_protection',
  // GH #338-#342 remainder (Bridge /24, standing EURO-MCP GO; design docs/DS-9.3.5-BRIDGE24-WORKBOOK-PROTECTION-DESIGN.md
  // "W3"): + protect_workbook / unprotect_workbook (workbook-protection-write.cjs; workbook.protection.write/v1, /24
  // only), verified by read_protection's additive workbook field (workbook.protection.read/v1). unprotect_workbook on
  // a currently locked workbook is refused credential-unobservable, unconditionally, until a future unit sources a
  // real credential detector.
  'protect_workbook', 'unprotect_workbook',
  // autofilter/3 (internal tracker; LANDED + LIVE PASS on the adapter path): + set_autofilter_range /
  // remove_autofilter -- filter.cjs's two AutoFilter-OBJECT shapes (the SAME bare SetAutoFilter() toggle, autofilter/2
  // Q1/Q3 MEASURED), census-less same as the other out-of-census releases above.
  'set_autofilter_range', 'remove_autofilter']);

// GH #228 (owner GO 2026-10-19): the DOCX WRITE allowlist the handler enforces is EXACTLY this set. Before the owner's GO this
// is the empty list (state "BEFORE" in docs/GH228-DOCX-WRITE-RELEASE-GATE-PROPOSAL.md); the released state names rewrite_paragraph only.
const ACCEPTED_DOCX_WRITE_ALLOWLIST = Object.freeze(['rewrite_paragraph', 'insert_paragraph_before', 'insert_paragraph_after', 'delete_paragraph', 'move_paragraph_before', 'move_paragraph_after', 'apply_list', 'set_list_level', 'indent_list_item', 'outdent_list_item', 'remove_list', 'replace_table_cell', 'format_text', 'insert_table_row_before', 'insert_table_row_after', 'delete_table_row', 'insert_table_column_before', 'insert_table_column_after', 'delete_table_column', 'merge_table_cells', 'split_table_cell', 'format_table', 'format_table_cell', 'set_table_dimensions', 'set_page_setup', 'edit_header', 'edit_footer', 'define_style', 'modify_style', 'set_numbering', 'set_list_type', 'add_footnote', 'add_endnote', 'add_link', 'add_bookmark', 'resolve_comment', 'reply_comment', 'add_comment_on_match', 'set_image_size', 'set_image_wrap', 'set_image_position', 'insert_table', 'insert_section_break', 'insert_image', 'insert_paragraphs', 'insert_shape', 'insert_chart', 'delete_image', 'replace_image', 'edit_comment', 'delete_comment', 'edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote', 'remove_bookmark', 'resize_shape', 'set_shape_fill', 'set_shape_corner_radius', 'set_shape_line', 'set_shape_position', 'set_chart_position', 'set_group_position', 'set_textbox_layout', 'set_textbox_text', 'delete_shape', 'resize_chart', 'delete_chart', 'remove_link', 'remove_section_break', 'update_table_of_contents', 'accept_all_changes', 'reject_all_changes', 'insert_text_tracked', 'delete_text_tracked', 'replace_text_tracked', 'accept_change', 'reject_change', 'set_core_properties', 'set_content_control_value', 'set_note_numbering', 'replace_text', 'insert_cross_reference', 'set_z_order', 'format_table_cell_text', 'format_chart', 'set_chart_data', 'group_drawings', 'ungroup_drawing', 'insert_page_break', 'set_image_alt_text', 'set_image_wrap_distances', 'set_shape_wrap_distances']); // GH488 U2 (parent #370/#426): + set_image_alt_text, dispatched through the word /11 Bridge (docx.image.docPr.altTitle.write/v1), provisional on the Bridge candidate being proven on a runtime (DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_ENTRIES starts empty) -- see write-tools.cjs / capabilities.cjs for the full note. GH #229/#230/#231: + format_text (docs/GH229..GH231 decision docs); GH #233: + the two insert intents; GH #234: + delete_paragraph; GH #235: + the two move intents; GH #236: + apply_list, set_list_level (set_list_type WITHHELD: on a shared numbering it ends DISPATCHED_OUTCOME_UNKNOWN and the DS persists the unsaved edit -- LIVE g236v1 ROUND6 + guncprobe, 2026-10-19); GH #237: + indent_list_item, outdent_list_item, remove_list; GH #249: + replace_table_cell // RELEASE 3 TRIM (2026-10-19) withheld these eight pending their own LIVE PASS; all eight are since RE-ADDED, each on its own LIVE PASS: define_style (GH #264, g3tri gh264), modify_style (GH #265, g3tri gh265), set_numbering (GH #248, g3tri gh248), set_list_type (GH #236b, g3tri gh236b), add_footnote + add_endnote (GH #267 B, g267v2 incl. R6 through the released handler), add_link (GH #266, release 3, g266v2), add_bookmark (GH #266, release 4, g266v3 ROUND8/8B) -- release 4: + resolve_comment, reply_comment, add_comment_on_match (GH #269c/#269d/#269e; handler LIVE PASS g269cv2 / g269dv1 / g269ev1) -- GH #308: + insert_table under the standing DOCX WRITE release GO; the RELEASE-ACCEPTANCE harness test/live/docx-gh308-insert-table-product.live.cjs has NOT yet been run by its author -- provisional on that run passing before landing -- GH #313: + insert_section_break under the same standing GO; the RELEASE-ACCEPTANCE harness test/live/docx-gh313-insert-section-break-product.live.cjs has NOT yet been run by its author -- provisional on that run passing before landing -- GH #306: + insert_image under the same standing GO -- its own RELEASE-ACCEPTANCE harness has SINCE run, LIVE PASS 5/5, LANDED (main 9094cb5c1, deployed 1.1.0-9094cb5c1a84) -- GH #322: + insert_paragraphs under the same standing GO (probe LIVE PASS, commit 48afe5074, routes A/B/C); the RELEASE-ACCEPTANCE harness has NOT yet been written/run -- provisional on that run passing before landing -- GH #309: + insert_shape under the same standing GO (probe rounds 1+2 LIVE PASS; its RELEASE-ACCEPTANCE harness docx-gh309-insert-shape-product.live.cjs LIVE PASS 6/6, gh271 insert_shape round PASS) -- GH #376: + edit_comment, delete_comment (RELEASE-ACCEPTANCE harness docx-edit-delete-comment-product.live.cjs LIVE PASS 9/9) -- GH #377: + edit_footnote, edit_endnote, delete_footnote, delete_endnote (RELEASE-ACCEPTANCE harness docx-edit-delete-note-product.live.cjs LIVE PASS 12/12) -- GH #378: + remove_bookmark (RELEASE-ACCEPTANCE harness docx-remove-bookmark-product.live.cjs LIVE PASS 4/4) -- GH #380: + resize_shape, set_shape_fill, set_shape_line, delete_shape, resize_chart, delete_chart (RELEASE-ACCEPTANCE harness test/live/docx-shape-chart-edit-delete-product.live.cjs LIVE PASS 9/9) -- GH #378: + remove_link (word /6 only; RELEASE-ACCEPTANCE harness test/live/docx-gh378-remove-link-product.live.cjs LIVE PASS 6/6 on production word /6 rev6e, docs/evidence/gh378-remove-link-20261109/prod-word6-remove-link-v6-six-rounds-pass.json) -- GH #382: + remove_section_break (RELEASE-ACCEPTANCE harness test/live/docx-gh382-section-break-removal-product.live.cjs LIVE PASS 4/4, docs/evidence/gh382-section-break-removal-20261109/u6-remove-section-break-four-rounds-pass.json) -- owner decision (2026-11-13): +5 Track Changes intents, LANDED+DEPLOYED+behaviourally-proven on production word /7: accept_all_changes (GH #472), reject_all_changes (GH #473), insert_text_tracked (GH #474), delete_text_tracked (GH #475), replace_text_tracked (GH #476) -- see write-tools.cjs's own DOCX_WRITE_ALLOWLIST comment for the full evidence citations. accept_change/reject_change (GH #470/#471) STAY WITHHELD -- GH #422: + update_table_of_contents (RELEASE-ACCEPTANCE harness test/live/docx-gh422-u4-toc-fields-write-product.live.cjs LIVE PASS 6/6 on v9, docs/evidence/gh422-docx-fields-toc-20261110/u4-table-of-contents-write-v9-6rounds-pass.json). Named boundaries: exactly ONE identifiable built-in TOC (document.toc, a content control's own docPartObj/docPartGallery marker, NEVER inferred from PAGEREF text); L1 requires the TOC's own entries to reflect the CURRENT heading set, in order (tocEntryHeadingText strips the trailing CRLF + tab-and-page-number before comparing), AND every block outside the TOC (the inventory's own per-block, text-based `toc` marker, EXACT equality against that SAME reduced form, with the heading block itself excluded STRUCTURALLY, never by content) unchanged; a document with no identifiable TOC refuses toc-not-identifiable rather than building a new one. NOT in scope: TOC creation, TOC style/options change, multi-TOC documents. -- GH #429: + set_core_properties, provisional on its own RELEASE-ACCEPTANCE harness's LIVE PASS (not yet run against this widened allowlist); see write-tools.cjs for the full note -- GH #421: + set_content_control_value, checkbox/date/dropdown write confirmed LIVE; provisional on its own RELEASE-ACCEPTANCE harness's LIVE PASS (not yet run); see write-tools.cjs for the full note -- GH #430: + set_note_numbering, added UNCONDITIONALLY refused (GH #412 LIVE CONFIRMED: no public setter at either level) -- GH #481 U2: that refusal is LIFTED, dispatched through the word /10 Bridge (docx.notes.numbering.write/v1), provisional on the Bridge candidate being proven on a runtime (DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_ENTRIES starts empty) -- see write-tools.cjs / capabilities.cjs for the full note -- GH #490: + replace_text (document-wide, literal, non-tracked find/replace), added under the same standing GO; engine mechanism LIVE PASS on all four probed cases (GH #490 U1c-U1f), its own RELEASE-ACCEPTANCE harness (test/live/docx-gh490-replace-text-product.live.cjs) has NOT yet been run -- provisional on that run passing; see write-tools.cjs for the full note -- GH #480 U4b kor6 (owner "ami kesz azt zarjuk", owner decision 2026-11-13): + accept_change, reject_change (GH #470/#471), withheld since 9b6a7b2b pending the word Bridge /8 -- the prod runtime is /10 since (GH #479 zaro komment, 2026-11-21), DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES already covers /8-/10 unchanged; RELEASE-ACCEPTANCE harness test/live/docx-gh480-u4b-accept-reject-release-acceptance.live.cjs, LIVE PASS through the registered docx_execute_task (identifier on a plain paragraph + stableKey on a table cell + stableKey on a list item + a retry round on an already-resolved stableKey -> named refusal, never guessed SATISFIED)
/** writeReleaseGate(state?) -> { ok, violations }. `state` overrides are for the static NEG controls only.
 * `format` ('xlsx' | 'docx') narrows the allowlist check to that format's own list; absent = both (the product_status view). */
function writeReleaseGate({ preconditions = WRITE_RELEASE_PRECONDITIONS, xlsxAllowlist, docxAllowlist, format } = {}) {
  // R3: check runtime lists independently, without loading the full XLSX WRITE handler.
  // Keep the accepted lists above independent: never use them as the runtime source.
  if ((format === undefined || format === 'xlsx') && !xlsxAllowlist) {
    xlsxAllowlist = require('./xlsx-write-allowlist.cjs').XLSX_WRITE_ALLOWLIST;
  }
  if ((format === undefined || format === 'docx') && !docxAllowlist) {
    docxAllowlist = require('./docx-write-allowlist.cjs').DOCX_WRITE_ALLOWLIST;
  }
  const violations = [];
  for (const [k, v] of Object.entries(preconditions)) if (v !== 'CLOSED') violations.push(`${k} is ${v}, not CLOSED`);
  for (const k of Object.keys(WRITE_RELEASE_PRECONDITIONS)) if (!(k in preconditions)) violations.push(`${k} missing`);
  const exact = (list, accepted) => list.length === accepted.length && new Set(list).size === list.length && accepted.every(i => list.includes(i));
  const x = format === 'docx' ? [] : [...(xlsxAllowlist || [])]; // a format this gate does not check compares nothing
  if ((format === undefined || format === 'xlsx') && !exact(x, ACCEPTED_XLSX_WRITE_ALLOWLIST)) {
    violations.push(`XLSX WRITE allowlist is not exactly the accepted six: ${x.join(',')}`);
  }
  const dx = format === 'xlsx' ? [] : [...(docxAllowlist || [])];
  if ((format === undefined || format === 'docx') && !exact(dx, ACCEPTED_DOCX_WRITE_ALLOWLIST)) {
    violations.push(`DOCX WRITE allowlist is not exactly the accepted ${ACCEPTED_DOCX_WRITE_ALLOWLIST.length}: ${dx.join(',')}`);
  }
  return { ok: violations.length === 0, violations };
}

/** The product exposure gate state (read-only, for product_status / --identity). */
function exposureGate() {
  const pre = Object.values(RELEASE_PRECONDITIONS).every(v => v === 'PASS');
  return {
    state: pre && EXPOSED_CAPABILITY_TOOLS.length > 0 ? 'CAPABILITIES_RELEASED' : 'CAPABILITIES_WITHHELD',
    releasedCapabilityTools: [...EXPOSED_CAPABILITY_TOOLS],
    releasePreconditions: RELEASE_PRECONDITIONS,
    writeReleasePreconditions: WRITE_RELEASE_PRECONDITIONS,
    writeReleaseGate: writeReleaseGate().ok ? 'PASS' : 'FAIL',
  };
}

const XLSX_CANDIDATES = ['write_range', 'clear_range', 'format_range', 'layout_range', 'merge_range', 'unmerge_range',
  'freeze_panes', 'unfreeze_panes', 'insert_rows', 'delete_rows', 'insert_columns', 'delete_columns', 'delete_cells', 'copy_range', 'move_range',
  'sort_range', 'set_validation', 'clear_validation', 'add_conditional_format', 'delete_conditional_format', 'filter_range',
  'clear_filter', 'set_defined_name', 'delete_defined_name', 'set_print_area', 'clear_print_area', 'set_print_titles',
  'clear_print_titles', 'create_sheet', 'rename_sheet', 'delete_sheet', 'move_sheet', 'copy_sheet', 'set_chart', 'rename_chart',
  'set_chart_title', 'set_chart_legend', 'set_chart_axis_title', 'set_page_layout', 'set_print_fit', 'set_header_footer',
  'set_page_break', 'set_first_page_number', 'set_print_centering', 'set_print_scale', 'set_paper_size',
  'set_header_footer_flag', 'create_pivot', 'refresh_pivot',
  // autofilter/3: set_autofilter_range / remove_autofilter
  'set_autofilter_range', 'remove_autofilter', 'replace_cell_text'];

/** The xlsx intents the adapter actually routes (planning only -- no editor, no dispatch). */
function xlsxRoutedIntents() {
  return XLSX_CANDIDATES.filter(intent => {
    const r = require('../adapters/xlsx/adapter.cjs').xlsxAdapter.planOperations({ steps: [{ id: 'x', intent }] });
    return !(r && typeof r.detail === 'string' && /not-migrated/.test(r.detail));
  });
}

const WITHHELD = 'WITHHELD: not released (EXPOSED_CAPABILITY_TOOLS names the READ tools, since M11.4b.1 xlsx_execute_task and, since GH #228, docx_execute_task; routed capabilities are reached only through those tools, and only while they are in that format\'s accepted WRITE allowlist)';

const RELEASED_DOCX = 'RELEASED (GH #228, owner GO 2026-10-19): reached through docx_execute_task, the accepted DOCX allowlist only, behind the per-format WRITE release gate';

/** Capability rows (one per routed intent). GH #262: `docx` now covers BOTH the 28 M4-migrated
 * intents (docxIntents.INTENTS) AND the post-M4 NEW_INTENTS (docx/capabilities.cjs) -- discovered
 * gap, not a design choice: this function iterated INTENTS only, so a NEW_INTENTS capability
 * (set_page_setup, the first of the five ever added to ACCEPTED_DOCX_WRITE_ALLOWLIST) was invisible
 * here even once released -- EXPOSE_IN_PRODUCT_MCP would silently read 'NO' for an actually-exposed
 * tool. docxRoutedIntents() (docx-write-tools.cjs) already unions both lists for routing; this
 * function did not, for the inventory. */
function capabilityInventory() {
  const rows = [];
  const docxIntents = require('../adapters/docx/intents.cjs');
  const { NEW_INTENTS: docxNewIntents } = require('../adapters/docx/capabilities.cjs');
  const docxMigrated = Array.isArray(docxIntents.INTENTS) ? docxIntents.INTENTS : Object.entries(docxIntents.INTENTS).map(([intent, v]) => ({ intent, ...v }));
  const docx = [...docxMigrated, ...docxNewIntents];
  for (const r of docx) {
    const released = ACCEPTED_DOCX_WRITE_ALLOWLIST.includes(r.intent); // GH #228 (RELEASED): reached only through docx_execute_task
    rows.push({ TOOL: `docx:${r.intent}`, SOURCE_MODULE: `src/adapters/docx/families (${r.family})`, FORMAT: 'DOCX', READ_WRITE: 'WRITE', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'nextcloud.url, broker.url', CURRENT_ACCEPTANCE: r.status, EXPOSE_IN_PRODUCT_MCP: released ? 'YES' : 'NO', REASON: released ? RELEASED_DOCX : WITHHELD });
  }
  for (const intent of xlsxRoutedIntents()) {
    rows.push({ TOOL: `xlsx:${intent}`, SOURCE_MODULE: 'src/adapters/xlsx/families', FORMAT: 'XLSX', READ_WRITE: 'WRITE', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'nextcloud.url, broker.url', CURRENT_ACCEPTANCE: 'ROUTED_BY_ADAPTER (M6/M7; released only via the final regression + EXPOSED_CAPABILITY_TOOLS)', EXPOSE_IN_PRODUCT_MCP: 'NO', REASON: WITHHELD });
  }
  return rows;
}

/** The MCP tool surface rows: the transport tools a product MCP would carry. */
const TOOL_ROWS = Object.freeze([
  { TOOL: 'product_status', SOURCE_MODULE: 'src/server/product-status.cjs', FORMAT: 'NONE', READ_WRITE: 'READ', AUTH_REQUIRED: 'NONE', CONFIG_REQUIRED: 'schemaVersion, nextcloud.url', CURRENT_ACCEPTANCE: 'ENTRYPOINT_ACCEPTANCE (test/acceptance/product-mcp-entrypoint.test.cjs)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'read-only product/runtime identity and health; touches no document; no secret in the answer' },
  { TOOL: 'xlsx_read', SOURCE_MODULE: 'src/server/read-tools.cjs (M11.3a handler + schema) -> driver readLive + src/adapters/xlsx/inventory.cjs', FORMAT: 'XLSX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'nextcloud.url, broker.url, playwright.path', CURRENT_ACCEPTANCE: 'M11.3a OFFLINE (test/acceptance/m11-3a-read-tools.test.cjs); accepted ops workbook_overview, read_range, read_validations; M11.3b.2 MCP release (offline acceptance test/acceptance/m11-3b2-read-mcp-release.test.cjs)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'M11.3b.2 READ release: accepted read operations only, pre-dispatch refusal, requester-own broker route, one session per process' },
  { TOOL: 'docx_read', SOURCE_MODULE: 'src/server/read-tools.cjs (M11.3a handler + schema) -> driver readLive + src/adapters/docx/inventory.cjs', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'nextcloud.url, broker.url, playwright.path', CURRENT_ACCEPTANCE: 'M11.3a OFFLINE (test/acceptance/m11-3a-read-tools.test.cjs); accepted ops read_text, read_formatting, read_tables, read_headers_footers, read_page_setup, read_bookmarks; M11.3b.2 MCP release (offline acceptance test/acceptance/m11-3b2-read-mcp-release.test.cjs)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'M11.3b.2 READ release: accepted read operations only, pre-dispatch refusal, requester-own broker route, one session per process' },
  { TOOL: 'xlsx_execute_task', SOURCE_MODULE: 'src/server/write-tools.cjs (M11.4a.1 handler + schema, M11.4a.2 canonical executor wiring) -> src/core/execution + src/adapters/xlsx', FORMAT: 'XLSX', READ_WRITE: 'WRITE', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'nextcloud.url, broker.url, playwright.path', CURRENT_ACCEPTANCE: 'M11.4a.1 OFFLINE handler/schema (test/acceptance/m11-4a1-write-handler.test.cjs): allowlist write_range, insert_rows, delete_rows, rename_sheet, unmerge_range, set_chart_title; M11.4a.2 OFFLINE executor wiring (test/acceptance/m11-4a2-executor-wiring.test.cjs); M11.4a.3 LIVE pre-measurement (docs/M11-4A3-LIVE-PREMEASUREMENT.md); M11.4b.1 OFFLINE MCP release (test/acceptance/m11-4b1-write-mcp-release.test.cjs); installed LIVE acceptance: M11.4b.2', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'M11.4b.1 XLSX WRITE release: exactly the six accepted intents, pre-dispatch refusal, requester-own broker route (WRITE), canonical executor, FORCESAVE_CONFIRMED persistence, one session per process; exposed only while the WRITE release gate holds' },
  { TOOL: 'docx_execute_task', SOURCE_MODULE: 'src/core/execution + src/adapters/docx', FORMAT: 'DOCX', READ_WRITE: 'WRITE', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'nextcloud.url, broker.url, playwright.path', CURRENT_ACCEPTANCE: 'GH #219 OFFLINE handler/contract (test/acceptance/m11-4b-docx-write-handler.test.cjs); GH #221 stored-content gate (test/acceptance/gh221-docx-stored-content-gate.test.cjs); GH #228 OFFLINE release (test/acceptance/gh228-docx-write-release.test.cjs); GH #229 OFFLINE release (test/acceptance/gh229-format-text-write-release.test.cjs); LIVE acceptance: test/live/docx-rewrite-paragraph-product.live.cjs, test/live/gh229-format-text-product.live.cjs', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #228 DOCX WRITE release (owner GO 2026-10-19): exactly the accepted DOCX allowlist (rewrite_paragraph), the per-format WRITE release gate, pre-dispatch refusal of every other intent, requester-own broker route' },
  { TOOL: 'document_create', SOURCE_MODULE: 'src/server/document-create-tool.cjs + document-create-seeds.cjs -> broker ds_job (DocBuilder) -> local file | broker nc_webdav create-only PUT', FORMAT: 'ANY', READ_WRITE: 'CREATE', AUTH_REQUIRED: 'REQUESTER_OWN_TOKEN (broker); the target decides the write', CONFIG_REQUIRED: 'broker.url', CURRENT_ACCEPTANCE: 'GH #305 OFFLINE (test/static/document-create-tool.test.cjs); LIVE: test/live/gh305-document-create-product.live.cjs', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #305 (owner decision A): a NEW docx/xlsx/pptx from a minimal seed via DocBuilder; never replaces an existing file; the nextcloud target answers the fileId co-editing takes next' },
  { TOOL: 'docx_render_pdf', SOURCE_MODULE: 'src/server/docx-render-pdf-tool.cjs + pdf-bytes.cjs -> broker ds_job (DocBuilder, ROUTE_II) -> local file', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url', CURRENT_ACCEPTANCE: 'GH #460 U1-U1d OFFLINE+LIVE probe (test/live/docx-gh460-pdf-conversion-route-probe.live.cjs); GH #460 U2 OFFLINE (test/static/docx-render-pdf-tool.test.cjs, test/static/pdf-bytes.test.cjs); LIVE: test/live/docx-gh460-render-pdf-acceptance.live.cjs', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #460 U3 (owner GO): a READ-ONLY inspection render of a SAVED docx to PDF via DocBuilder; never claims the PDF matches the original byte-for-byte; writes only to a LOCAL target, never Nextcloud, never overwrites an existing file; no PDF editing, no rasterization' },
  { TOOL: 'pdf_render_pages', SOURCE_MODULE: 'src/server/pdf-render-pages-tool.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftoppm) -> requester-own Nextcloud read (+ broker ds_job ROUTE_II for a docx) -> local PNG directory', FORMAT: 'PDF', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftoppm, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #461 U3 OFFLINE (test/static/pdf-render-pages-tool.test.cjs, test/static/pdf-source.test.cjs, test/static/pdf-poppler.test.cjs); LIVE: U5', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #461 U4 (owner GO): a READ-ONLY raster preview of a reference PDF or a saved docx; writes only into a NEW local directory, never Nextcloud, never an existing directory; a PDF that needs a user password is refused (PDF_ENCRYPTED); no PDF editing' },
  { TOOL: 'pdf_page_geometry', SOURCE_MODULE: 'src/server/pdf-page-geometry-tool.cjs + pdf-layout.cjs + pdf-word-bbox.cjs + pdf-source.cjs (poppler pdftotext, pdfinfo, pdffonts, pdftohtml) -> requester-own Nextcloud read (+ broker ds_job ROUTE_II for a docx)', FORMAT: 'PDF', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftotext, pdfinfo, pdffonts; pdftohtml for per-span fonts) on the MCP host', CURRENT_ACCEPTANCE: 'GH #435 U2 OFFLINE (test/static/pdf-page-geometry-tool.test.cjs, test/static/pdf-layout.test.cjs, test/static/pdf-source.test.cjs); LIVE: U5', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #461 U4 (owner GO): a READ-ONLY page-geometry read (media/crop boxes, rotation, text boxes per word or line in PDF points, poppler reading order, fonts) of a reference PDF or a saved docx; an image-only PDF is refused by name (PDF_NO_TEXT_LAYER); writes only an optional NEW local .json; no PDF editing' },
  { TOOL: 'pdf_compare_pages', SOURCE_MODULE: 'src/server/pdf-compare-pages-tool.cjs + pdf-visual-diff.cjs + pdf-ppm.cjs + png-write.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftoppm, pdftotext, pdfinfo) -> requester-own Nextcloud read of BOTH files (+ broker ds_job ROUTE_II for a docx) -> local diff PNG + result.json directory', FORMAT: 'PDF', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftoppm, pdftotext, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #462 U1 + U2 OFFLINE (test/static/pdf-visual-diff-core.test.cjs, test/static/pdf-compare-pages-tool.test.cjs); LIVE: U4', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #462 U3 (standing EURO-MCP release GO): a READ-ONLY per-page visual comparison of a reference and a candidate (PDF or saved docx): regions in PDF points with a kind and a categorical confidence, a text-layer diff, a verdict that is never a silent match; writes only diff-<n>.png and result.json into a NEW local directory, never Nextcloud, never an existing directory; a PDF that needs a user password is refused (PDF_ENCRYPTED); no PDF editing' },
  { TOOL: 'pdf_graphics_inventory', SOURCE_MODULE: 'src/server/pdf-graphics-inventory-tool.cjs + pdf-graphics-svg.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftocairo -svg, pdfimages, pdfinfo) -> requester-own Nextcloud read (+ broker ds_job ROUTE_II for a docx) -> optional new local .json', FORMAT: 'PDF', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftocairo, pdfimages, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #436 U1 + U2 OFFLINE (test/static/pdf-graphics-svg.test.cjs, test/static/pdf-graphics-inventory-tool.test.cjs); LIVE: U4', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #436 U3 (standing EURO-MCP release GO): a READ-ONLY per-page inventory of the vector paths and raster images of a reference PDF or a saved docx in paint order (frame in PDF points, fill / stroke / opacity / width / dash, shape, image matrix and pixel size) with named flags for what cannot be read as a plain element (gradient, pattern, clip, soft mask, a blend-mode page); text is only counted; writes only an optional NEW local .json, never Nextcloud, never a PDF; a PDF that needs a user password is refused (PDF_ENCRYPTED); no PDF editing' },
  { TOOL: 'pdf_table_geometry', SOURCE_MODULE: 'src/server/pdf-table-geometry-tool.cjs + pdf-table-geometry.cjs + pdf-graphics-svg.cjs + pdf-word-bbox.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftocairo -svg, pdftotext -bbox, pdfinfo) -> requester-own Nextcloud read (+ broker ds_job ROUTE_II for a docx) -> optional new local .json', FORMAT: 'PDF', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftocairo, pdftotext, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #437 U1 + U2 OFFLINE (test/static/pdf-table-geometry.test.cjs, test/static/pdf-table-geometry-tool.test.cjs); LIVE: U4', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #437 U3 (standing EURO-MCP release GO): a READ-ONLY per-page INFERENCE of the tables of a reference PDF or a saved docx -- ruled grids (cells, merged spans, row / column boundaries in PDF points, the words in each cell), rows-from-rules-only tables, boxes / card rows and borderless multi-column regions -- each with a categorical confidence and named ambiguity flags; a table is inferred, not read, and a borderless region is reported as AMBIGUOUS_TABLE_OR_COLUMNS with its gutters, never as a guessed grid; writes only an optional NEW local .json, never Nextcloud, never a PDF; a PDF that needs a user password is refused (PDF_ENCRYPTED); no PDF editing' },
  { TOOL: 'pdf_chart_semantics', SOURCE_MODULE: 'src/server/pdf-chart-semantics-tool.cjs + pdf-chart-semantics.cjs + pdf-graphics-svg.cjs + pdf-word-bbox.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftocairo -svg, pdftotext -bbox, pdfinfo) -> requester-own Nextcloud read (+ broker ds_job ROUTE_II for a docx) -> optional new local .json', FORMAT: 'PDF', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftocairo, pdftotext, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #438 U1 + U2 OFFLINE (test/static/pdf-chart-semantics.test.cjs, test/static/pdf-chart-semantics-tool.test.cjs); LIVE: test/live/pdf-chart-semantics-acceptance.live.cjs (U4)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #438 U3 (standing EURO-MCP release GO): a READ-ONLY per-page INFERENCE of the charts of a reference PDF or a saved docx -- bar / line / pie / area / scatter marks and pyramid bands (series by colour, legend names, category labels, the value axis scale fitted from the tick labels, and the values READ off it, never exact source data) -- and of flow diagrams (nodes, connectors, arrowheads, direction, unattached ends), each with a categorical confidence and named ambiguity flags; a mark is inferred, not read: an unreadable scale gives null values (SCALE_UNKNOWN), a donut gives NO_SHARED_VERTEX and no percent, an image chart is RASTER_CHART_NOT_ANALYSABLE; writes only an optional NEW local .json, never Nextcloud, never a PDF; a PDF that needs a user password is refused (PDF_ENCRYPTED); no PDF editing' },
  { TOOL: 'docx_table_render_geometry', SOURCE_MODULE: 'src/server/docx-table-render-geometry-tool.cjs + docx-table-render-geometry.cjs + docx-table-structure.cjs + pdf-table-geometry-tool.cjs + pdf-table-geometry.cjs + pdf-graphics-svg.cjs + pdf-word-bbox.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftocairo -svg, pdftotext -bbox, pdfinfo) -> requester-own Nextcloud read + broker ds_job ROUTE_II render of the SAME docx bytes -> optional new local .json', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftocairo, pdftotext, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #452 U1 + U2 OFFLINE (test/static/docx-table-structure.test.cjs, test/static/docx-table-render-geometry.test.cjs, test/static/docx-table-render-geometry-tool.test.cjs); LIVE: test/live/docx-table-render-geometry-acceptance.live.cjs (U4)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #452 U3 (standing EURO-MCP release GO): a READ-ONLY pairing of each top-level table of a SAVED docx with its place in the ROUTE_II render of the same bytes -- status (PAIRED | PAIRED_SPILLS | PARTIAL | UNPAIRED | AMBIGUOUS), a categorical confidence with its basis, named flags (repeated header, a row split across pages, a cantSplit row the render split anyway, a nested table drawn as a refined grid, identical tables paired by order only) and per cell its (table, row, cell) position, grid span and page boxes in PDF points; the geometry is the RENDERED layout of THIS engine, not a property of the document, an unsaved editor state is invisible, a table that cannot be paired gets its status and evidence, never guessed boxes; writes only an optional NEW local .json, never Nextcloud, never a PDF, never the document; a PDF source is refused (SOURCE_NOT_DOCX)' },
  { TOOL: 'docx_rendered_objects', SOURCE_MODULE: 'src/server/docx-rendered-objects-tool.cjs + docx-rendered-objects.cjs + docx-body-structure.cjs + docx-table-render-geometry.cjs + docx-table-structure.cjs + pdf-table-geometry-tool.cjs + pdf-graphics-inventory-tool.cjs + pdf-word-bbox.cjs + pdf-graphics-svg.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftotext -bbox, pdftocairo -svg, pdfimages, pdfinfo) -> requester-own Nextcloud read + broker ds_job ROUTE_II render of the SAME docx bytes -> optional new local .json', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftotext, pdftocairo, pdfimages, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #456 U1 + U2 OFFLINE (test/static/docx-body-structure.test.cjs, test/static/docx-rendered-objects.test.cjs, test/static/docx-rendered-objects-tool.test.cjs); LIVE: test/live/docx-rendered-objects-acceptance.live.cjs (U4)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #456 U3 (standing EURO-MCP release GO): a READ-ONLY report of the page and the bounding box (PDF points) of each BODY ELEMENT of a SAVED docx -- paragraphs (with spill fragments), tables (through the docx_table_render_geometry pairing), pictures and drawings (shapes, lines, text boxes, groups) -- as the ROUTE_II render of the same bytes draws them, with a page index, a categorical confidence with its basis and named flags (identical text paired by order only, a list label / a field / a footnote mark / a tab leader the render draws differently, a drawing paired by size only or by its text anchor, a picture paired among equal sizes); the geometry is the RENDERED INK of THIS engine, not the paragraph frame and not a property of the document, an unsaved editor state is invisible, an element that cannot be paired gets its status and evidence and never a guessed box, a page the render read could not cover is named (RENDER_UNAVAILABLE); writes only an optional NEW local .json, never Nextcloud, never a PDF, never the document; a PDF source is refused (SOURCE_NOT_DOCX)' },
  { TOOL: 'docx_rendered_lines', SOURCE_MODULE: 'src/server/docx-rendered-lines-tool.cjs + docx-rendered-lines.cjs + docx-render-overflow.cjs + docx-render-drift.cjs + docx-rendered-objects-tool.cjs + docx-rendered-objects.cjs + docx-body-structure.cjs + docx-table-render-geometry.cjs + docx-table-structure.cjs + pdf-table-geometry-tool.cjs + pdf-graphics-inventory-tool.cjs + pdf-word-bbox.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftotext -bbox, pdftocairo -svg, pdfimages, pdfinfo) -> requester-own Nextcloud read + broker ds_job ROUTE_II render of the SAME docx bytes (and of an optional reference docx) -> optional new local .json', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftotext, pdftocairo, pdfimages, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #457 U1 + U2 OFFLINE (test/static/docx-gh457-u1-lines.test.cjs, docx-gh457-u1-overflow.test.cjs, docx-gh457-u1-drift.test.cjs, docx-rendered-lines-tool.test.cjs); LIVE: test/live/docx-rendered-lines-acceptance.live.cjs (U4)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #457 U3 (standing EURO-MCP release GO): a READ-ONLY report of the RENDERED LINES of each text element of a SAVED docx (lineCount, page fragments, the line text and box with lines:"full", hyphens, orphan / widow lines), the text that sits OUTSIDE its container (text boxes and shapes against their drawn rectangle, table cells through the docx_table_render_geometry pairing; an auto-grow box is NOT_OBSERVABLE), and the SOURCE of a pagination drift against a reference saved docx or a PDF of another producer (a reference of another producer is capped ONSET_ONLY); the geometry is the RENDERED INK of THIS engine, not a property of the document, an unsaved editor state is invisible, an element that cannot be paired gets its status and never a guessed box, a page the render read could not cover is named (RENDER_UNAVAILABLE); writes only an optional NEW local .json, never Nextcloud, never a PDF, never the document; a PDF source is refused (SOURCE_NOT_DOCX)' },
  { TOOL: 'docx_reference_map', SOURCE_MODULE: 'src/server/docx-reference-map-tool.cjs + docx-reference-map.cjs + docx-rendered-objects-tool.cjs + docx-rendered-objects.cjs + docx-body-structure.cjs + docx-table-render-geometry.cjs + docx-table-structure.cjs + pdf-compare-pages-tool.cjs + pdf-visual-diff.cjs + pdf-table-geometry-tool.cjs + pdf-graphics-inventory-tool.cjs + pdf-word-bbox.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftotext -bbox, pdftocairo -svg, pdfimages, pdfinfo, pdftoppm) -> requester-own Nextcloud read + broker ds_job ROUTE_II render of the target docx (and of a reference docx) -> optional new local .json (and the #462 files in an optional new local directory)', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftotext, pdftocairo, pdfimages, pdfinfo, pdftoppm) on the MCP host', CURRENT_ACCEPTANCE: 'GH #465 U1 + U2 OFFLINE (test/static/docx-reference-map.test.cjs, test/static/docx-reference-map-tool.test.cjs); LIVE: test/live/docx-reference-map-acceptance.live.cjs (U4)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #465 U3 (standing EURO-MCP release GO): a READ-ONLY correspondence map between a REFERENCE (a PDF of any producer, or a docx) and a SAVED docx, keyed by the BODY ELEMENT (its text anchor, type and geometry -- never position alone): for each body element, picture, drawing and header / footer the SOURCE coordinates on the reference (PDF points) and the POST-RENDER coordinates on the ROUTE_II render of the docx, a named status (MAPPED, NO_TEXT, AMBIGUOUS, PARTIAL, UNMAPPED with its reason: the reference text differs at a named token, the element is not in the reference, an object neither side draws), the page offset, a different page count NAMED, and an identity of body index (volatile) + token hash (stable while the text is) with a map digest that is the same for the same pair twice; optionally the visual-diff regions (ready, or the #462 comparison run in-process) located on the objects -- LOCATED, AMBIGUOUS_ACROSS, UNMAPPED with the reason; the geometry is the RENDERED INK, an unsaved editor state is invisible, nothing is guessed; writes only an optional NEW local .json (and the #462 files in a NEW directory), never Nextcloud, never the document; a PDF target is refused (SOURCE_NOT_DOCX)' },
  { TOOL: 'docx_effective_fonts', SOURCE_MODULE: 'src/server/docx-effective-fonts-tool.cjs + docx-effective-fonts.cjs + docx-body-structure.cjs + pdf-word-bbox.cjs + pdf-layout.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdftotext -bbox, pdffonts, pdftohtml -xml, pdfinfo) -> requester-own Nextcloud read + broker ds_job ROUTE_II render of the SAME docx bytes -> optional new local .json', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdftotext, pdffonts, pdftohtml, pdfinfo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #459 U1a + U1b + U1c OFFLINE (test/static/docx-effective-fonts.test.cjs, test/static/docx-effective-fonts-tool.test.cjs, on the REAL DS 9.3.5 capture fixtures); LIVE: test/live/docx-gh459-u1d-effective-fonts-acceptance.live.cjs (U1d)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #459 U1d (standing EURO-MCP release GO): a READ-ONLY comparison, per RUN of every body paragraph of a SAVED docx, of the DECLARED font (the run, its character style, its paragraph style chain, the document defaults; a theme font is named unresolved) with the font the ROUTE_II render of the same bytes ACTUALLY used (family, bold / italic from the font table, embedded, integer-point size and the true half-point size where the face has a measured box ratio, the word ink width, the line-box height, the line pitch of a run of two or more lines) and a named status: EXACT, SUBSTITUTED:METRIC_COMPATIBLE, SUBSTITUTED:FALLBACK (ONLY with the declared side: a missing font and Arial are the SAME bytes in the PDF), SUBSTITUTED:UNMEASURED_PAIR, SPLIT_BY_SCRIPT (ascii and hAnsi letters drawn with two families), or UNOBSERVABLE:<reason>; the substitution table is the measured data of ONE render host (DS 9.3.5) and is echoed with its version; TABLES AND CONTENT CONTROLS ARE NOT READ (named NOT_READ); a declared bold that the render draws with a regular face is flagged (styleMatchesDeclared false) -- a synthetic emboldening and a missing bold face are NOT told apart by the PDF font table; an unsaved editor state is invisible, nothing is guessed; writes only an optional NEW local .json, never Nextcloud, never the document; a PDF source is refused (SOURCE_NOT_DOCX)' },
  { TOOL: 'docx_editable_objects', SOURCE_MODULE: 'src/server/docx-editable-objects-tool.cjs + docx-editable-objects.cjs + docx-body-structure.cjs + pdf-word-bbox.cjs + pdf-layout.cjs + pdf-graphics-svg.cjs + pdf-source.cjs + pdf-poppler.cjs (poppler pdfinfo, pdftotext -bbox, pdftocairo -svg) -> requester-own Nextcloud read + broker ds_job ROUTE_II render of the SAME docx bytes -> optional new local .json', FORMAT: 'DOCX', READ_WRITE: 'READ', AUTH_REQUIRED: 'REQUESTER_OWN_NC_CREDENTIAL (via broker)', CONFIG_REQUIRED: 'broker.url; poppler (pdfinfo, pdftotext, pdftocairo) on the MCP host', CURRENT_ACCEPTANCE: 'GH #463 U1a + U1b OFFLINE (test/static/docx-editable-objects.test.cjs, test/static/docx-editable-objects-tool.test.cjs, on the REAL DS 9.3.5 capture fixtures test/fixtures/gh463-editable-objects/); LIVE: test/live/docx-gh463-u1c-editable-objects-acceptance.live.cjs (U1c)', EXPOSE_IN_PRODUCT_MCP: 'YES', REASON: 'GH #463 U1c (standing EURO-MCP release GO): a READ-ONLY, FACTS-ONLY inventory of the native object kinds of a SAVED docx (stored-package census: paragraphs, tables, pictures, shapes, text boxes, groups, lines, charts, content controls, page sizes) and, per page of the ROUTE_II render of the same bytes, the word count, the painted rasters with their measured coverage of the page and the named indicators NO_TEXT_LAYER, FULL_PAGE_RASTER, TEXT_LAYER_PRESENT_UNDER_RASTER, PICTURE_ONLY_PAGE_IN_DOCX with a strict flattening conjunction (INDICATED | NOT_INDICATED | UNOBSERVABLE:<reason>). It reports technical facts and named NOT_MEASURED cases and never judges the document (no verdict, no score, no advice): text inside a picture, a table built without w:tbl, a picture-filled shape and an unsaved editor state are NOT measured; RENDER_IMAGE_UNEXPLAINED is not reported without the #456 pairing. The raster placement is resolved from the render SVG because the DS paints a picture through a pattern that pdfimages and pdf_graphics_inventory do not see. The document is never edited; writes only an optional new local .json.' },
]);

/**
 * The tools the server lists: the read-only infrastructure tool, plus released capability tools when every precondition
 * passes; a WRITE tool additionally needs the WRITE release gate. `writeGate`: a gate-state override for the static NEG
 * controls only (the server always calls this without arguments).
 */
function exposedTools({ writeGate } = {}) {
  const pre = Object.values(RELEASE_PRECONDITIONS).every(v => v === 'PASS');
  // GH #228: the WRITE gate is per format -- an xlsx tool never waits on the docx allowlist, nor the other way round
  // GH #305: a CREATE tool edits nothing that exists, so no WRITE allowlist applies to it
  const releasable = r => r.READ_WRITE === 'READ' || r.READ_WRITE === 'CREATE' || (r.FORMAT === 'XLSX' && writeReleaseGate({ ...writeGate, format: 'xlsx' }).ok) || (r.FORMAT === 'DOCX' && writeReleaseGate({ ...writeGate, format: 'docx' }).ok);
  return TOOL_ROWS.filter(r => r.EXPOSE_IN_PRODUCT_MCP === 'YES' && (r.FORMAT === 'NONE' && r.READ_WRITE === 'READ' || pre && EXPOSED_CAPABILITY_TOOLS.includes(r.TOOL) && releasable(r))).map(r => r.TOOL);
}

module.exports = { EXPOSED_CAPABILITY_TOOLS, RELEASE_PRECONDITIONS, WRITE_RELEASE_PRECONDITIONS, ACCEPTED_XLSX_WRITE_ALLOWLIST, ACCEPTED_DOCX_WRITE_ALLOWLIST, writeReleaseGate, exposureGate, TOOL_ROWS, capabilityInventory, exposedTools, xlsxRoutedIntents };
