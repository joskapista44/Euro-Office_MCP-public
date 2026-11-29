'use strict';

/**
 * Static gate: the product MCP exposes EXACTLY { product_status, xlsx_read, docx_read, xlsx_execute_task, docx_execute_task }
 * (owner decisions M11.3b.2 and M11.4b.1, owner channel; docx_execute_task = GH #228, PROPOSED STATE, owner decision
 * pending -- BEFORE the owner's GO this set is the four tools without it and EXPECTED_WITHHELD is ['docx_execute_task']). Nothing
 * else may appear and no other routed write capability is released. Each WRITE tool is served only while ITS OWN FORMAT's half of
 * the WRITE release gate holds (M11.4a.1/2/3 CLOSED + the exact accepted allowlist of that format). Changing the exposed set is a
 * release decision: this gate must be changed in the same diff, on purpose.
 * GH #305 (owner decision A, standing EURO-MCP release GO): + document_create -- a CREATE tool: it edits nothing that exists,
 * so no WRITE allowlist withholds it; it never replaces a file.
 * GH #460 U3 (owner GO): + docx_render_pdf -- a READ tool: it mutates no document (the PDF is a local inspection
 * artifact), so no WRITE allowlist withholds it either, same as document_create.
 * GH #456 U3 (standing EURO-MCP release GO): + docx_rendered_objects -- a READ tool (a SAVED docx -> the page and bounding box of each body element, paragraph / table / picture / drawing, paired with the render of the same bytes, an optional new local .json); no WRITE allowlist applies.
 * GH #457 U3 (standing EURO-MCP release GO): + docx_rendered_lines -- a READ tool (a SAVED docx -> the rendered lines, the text outside its container, the source of a pagination drift, an optional new local .json); no WRITE allowlist applies.
 * GH #465 U3 (standing EURO-MCP release GO): + docx_reference_map -- a READ tool (a saved docx + a reference -> the correspondence map of its body elements, pictures, drawings and furniture, optionally the visual-diff regions located on them, an optional new local .json); no WRITE allowlist applies.
 * GH #452 U3 (standing EURO-MCP release GO): + docx_table_render_geometry -- a READ tool (a SAVED docx -> its tables paired with the render of the same bytes, an optional new local .json); no WRITE allowlist applies.
 * GH #438 U3 (standing EURO-MCP release GO): + pdf_chart_semantics -- a READ tool (a PDF / saved docx -> per-page inferred charts and flow diagrams, an optional new local .json); no WRITE allowlist applies.
 * GH #437 U3 (standing EURO-MCP release GO): + pdf_table_geometry -- a READ tool (a PDF / saved docx -> per-page inferred tables, an optional new local .json); no WRITE allowlist applies.
 * GH #436 U3 (standing EURO-MCP release GO): + pdf_graphics_inventory -- a READ tool (a PDF / saved docx -> per-page vector paths and images, an optional new local .json); no WRITE allowlist applies.
 * GH #462 U3 (standing EURO-MCP release GO): + pdf_compare_pages -- a READ tool (two PDFs / saved docx -> diff PNGs + result.json in a new local directory); no WRITE allowlist applies.
 * GH #461 / #435 U4 (owner GO): + pdf_render_pages, pdf_page_geometry -- READ tools over a reference PDF / a saved docx (local previews, geometry); no WRITE allowlist applies.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { EXPOSED_CAPABILITY_TOOLS, TOOL_ROWS, exposedTools, capabilityInventory, writeReleaseGate, WRITE_RELEASE_PRECONDITIONS, ACCEPTED_XLSX_WRITE_ALLOWLIST, ACCEPTED_DOCX_WRITE_ALLOWLIST } = require('../../src/server/tools.cjs');
const { buildServerTools } = require('../../src/server/server-tools.cjs');
const W = require('../../src/server/write-tools.cjs');

const EXPECTED_EXPOSED = Object.freeze(['product_status', 'xlsx_read', 'docx_read', 'xlsx_execute_task', 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects']);
const EXPECTED_WITHHELD = Object.freeze([]);
const EXPECTED_CAPABILITY_TOOLS = Object.freeze(['xlsx_read', 'docx_read', 'xlsx_execute_task', 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects']);
// GH #228 (PROPOSED): the one DOCX WRITE intent the owner is asked to release
// GH #378 U2b-2 + GH #382 U4 allowlist-release (2026-11-09): + remove_link, remove_section_break
const DOCX_ALLOWLIST = Object.freeze(['rewrite_paragraph', 'insert_paragraph_before', 'insert_paragraph_after', 'delete_paragraph', 'move_paragraph_before', 'move_paragraph_after', 'apply_list', 'set_list_level', 'indent_list_item', 'outdent_list_item', 'remove_list', 'replace_table_cell', 'format_text', 'insert_table_row_before', 'insert_table_row_after', 'delete_table_row', 'insert_table_column_before', 'insert_table_column_after', 'delete_table_column', 'merge_table_cells', 'split_table_cell', 'format_table', 'format_table_cell', 'set_table_dimensions', 'set_page_setup', 'edit_header', 'edit_footer', 'define_style', 'modify_style', 'set_numbering', 'set_list_type', 'add_footnote', 'add_endnote', 'add_link', 'add_bookmark', 'resolve_comment', 'reply_comment', 'add_comment_on_match', 'set_image_size', 'set_image_wrap', 'set_image_position', 'insert_table', 'insert_section_break', 'insert_image', 'insert_paragraphs', 'insert_shape', 'insert_chart', 'delete_image', 'replace_image', 'edit_comment', 'delete_comment', 'edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote', 'remove_bookmark', 'resize_shape', 'set_shape_fill', 'set_shape_corner_radius', 'set_shape_line', 'set_shape_position', 'set_chart_position', 'set_group_position', 'set_textbox_layout', 'set_textbox_text', 'delete_shape', 'resize_chart', 'delete_chart', 'remove_link', 'remove_section_break', 'update_table_of_contents', 'accept_all_changes', 'reject_all_changes', 'insert_text_tracked', 'delete_text_tracked', 'replace_text_tracked', 'accept_change', 'reject_change', 'set_core_properties', 'set_content_control_value', 'set_note_numbering', 'replace_text', 'insert_cross_reference', 'set_z_order', 'format_table_cell_text', 'format_chart', 'set_chart_data', 'group_drawings', 'ungroup_drawing', 'insert_page_break', 'set_image_alt_text', 'set_image_wrap_distances', 'set_shape_wrap_distances']);
// the owner-accepted XLSX WRITE set (M11.4a.0 six + X-N01 format_range, numberFormat-only, owner decision 2026-10-12;
// + W1a's 5 census-ACCEPTED_WRITE intents, owner decision 2026-10-13; + W1d's 10 more, same decision, 2026-10-13)
const ALLOWLIST = Object.freeze(['write_range', 'insert_rows', 'delete_rows', 'rename_sheet', 'unmerge_range', 'set_chart_title', 'format_range',
  'merge_range', 'sort_range', 'add_conditional_format', 'set_print_area', 'layout_range',
  'freeze_panes', 'unfreeze_panes', 'set_validation', 'clear_validation', 'delete_conditional_format',
  'clear_filter', 'clear_print_area', 'create_sheet', 'rename_chart', 'set_chart_axis_title', 'clear_range',
  // X-O04/11 (owner decision "B", internal tracker): marker/gridlines, verified via the X-O04/10 bridge read
  'set_chart_style',
  // L-04 (owner decision 2026-10-14): the column twins of insert_rows / delete_rows
  'insert_columns', 'delete_columns',
  // L-05 (owner decision 2026-10-15): delete_sheet
  'delete_sheet',
  // L-05/2: move_sheet
  'move_sheet',
  // L-07: set_chart, set_chart_legend
  'set_chart', 'set_chart_legend',
  // L-06: copy_range
  'copy_range',
  // X-O07/4b (internal tracker): copy_chart, v1 scope (type/series/title/legend/axis-titles/position only)
  'copy_chart',
  // L-05/3: copy_sheet (the B03 boundary lifted, owner decision)
  'copy_sheet',
  // L-06/b (owner decision, zero 2026-10-15): move_range -- the caller never supplies `expect`
  'move_range',
  // X-O07/3 (internal tracker; X-O07/2 LIVE MEASURED and reviewed): verified via the X-O07/2 DS
  // Bridge /13 WRITE round-trip, same release convention as set_chart_style above.
  'delete_chart',
  // L-11/2 (owner decision "A", the owner, owner channel, the answer to 36637): filter_range, SMALL workbooks only
  'filter_range',
  // GH #138 U1 (owner GO on the #141 roadmap): set_defined_name / delete_defined_name, verified by read_defined_names
  'set_defined_name', 'delete_defined_name',
  // L-18/1 (internal tracker): delete_cells -- block-shift up|left, scoped to the LIVE-measured probe shape
  'delete_cells',
  // GH #138 U2 (same roadmap GO): set_print_titles / clear_print_titles, verified by read_defined_names's `titles` projection
  'set_print_titles', 'clear_print_titles',
  // GH #138 U3 (same roadmap GO): set_page_layout, verified by read_page_setup
  'set_page_layout',
  // GH #139 U2 (same #141 roadmap GO as GH #138; the GH #139 U1 matrix's own C16 gap): move_chart,
  // verified by read_drawings's own pos fields
  'move_chart',
  // GH #139 U3 (same #141 roadmap GO): insert_shape / insert_image, verified by read_drawings
  'insert_shape', 'insert_image',
  // GH #137 U2 (same #141 roadmap GO; READ mirror released in U1): format_run, verified by read_runs
  'format_run',
  // GH #138 U4 (same #141 roadmap GO as GH #138/#139): the remaining 8 print.cjs intents -- fit,
  // header/footer text, manual page breaks, first page number, print centering, scale, paper size,
  // header/footer flags. The write path migrated off the B10 boundary onto the DS Bridge WRITE
  // sheet.printSettings.write/v1 (/7+) in M11.5b.4, verified by read_page_setup's `print` field.
  'set_print_fit', 'set_header_footer', 'set_page_break', 'set_first_page_number', 'set_print_centering',
  'set_print_scale', 'set_paper_size', 'set_header_footer_flag',
  // GH #140 U4 (owner GO on the #141 roadmap): refresh_pivot, verified by read_pivots
  'refresh_pivot',
  // GH #140 U3 (same #141 roadmap GO; docs/GH140-PIVOT-CONTRACT.md section 4): create_pivot -- census
  // ACCEPTED_WRITE, verified by read_pivots (GH #140 U2, already released)
  'create_pivot',
  // GH #301 D4: write_array_formula -- SetFormulaArray over an empty, unbordered area
  'write_array_formula',
  // GH #300 K2: add_comment -- the author is the authenticated session user, verified by read_comments (K1)
  'add_comment',
  // GH #348 / #349: edit_comment / delete_comment -- only the session user's own comment, verified by read_comments (K1)
  'edit_comment',
  'delete_comment',
  // GH #350 / #351: reply_to_comment / set_comment_resolved, verified by read_comments (K1)
  'reply_to_comment',
  'set_comment_resolved',
  // GH #302 G4: set_shape_text -- a shape's paragraphs through GetContent, verified by read_drawings' text
  'set_shape_text',
  // GH #433 U2: replace_shape_text -- a PARTIAL find/replace on a shape's text, run-level only
  // (shape-text-replace.cjs), verified the same way, by read_drawings' text
  'replace_shape_text',
  // GH #302 G5: set_chart_point_data_label -- SetShowPointDataLabel, verified by read_charts' effectiveLabels
  'set_chart_point_data_label',
  // GH #302 G7: set_shape_rotation -- SetRotation, verified by read_drawings' rotation
  'set_shape_rotation',
  // GH #303 R1: set_sheet_visibility -- SetVisible, verified by read_sheet_state's visibility
  'set_sheet_visibility',
  // GH #300 L2: set_hyperlink / remove_hyperlink -- single-cell, external-only, verified by read_hyperlinks (L1)
  'set_hyperlink', 'remove_hyperlink',
  // GH #510: replace_cell_text -- the public ApiRange.Replace on text cells, verified by read_range after a named settle
  'replace_cell_text',
  // GH #298 D: create_table -- PUBLIC FormatAsTable, verified by read_tables (Bridge /18)
  'create_table',
  // GH #336 / #337: the four table row / column intents -- verified by read_tables + the shifted band's cells
  'insert_table_rows', 'delete_table_rows', 'insert_table_columns', 'delete_table_columns',
  'set_table_style', 'set_table_flag', 'set_table_totals_row', 'rename_table', 'resize_table',
  // GH #354/#355: the print LAYOUT intents (Bridge /21 sheet.printSettings.write/v2)
  'set_header_footer_margin', 'set_page_order',
  // GH #338-#342: the passwordless protection intents (Bridge /22 sheet.protection.write/v1 + sheet.cellProtection.write/v1)
  'protect_sheet', 'unprotect_sheet', 'set_cell_protection',
  // GH #338-#342 remainder: the workbook-level passwordless lock (Bridge /24 workbook.protection.write/v1)
  'protect_workbook', 'unprotect_workbook',
  // fa7244ac/3: set_autofilter_range / remove_autofilter -- the AutoFilter-object toggle (ref/2 Q1/Q3 MEASURED)
  'set_autofilter_range', 'remove_autofilter']);

/** judge({ exposed, capabilityList, rows }) -> list of violations (empty = exact). Pure, so the NEG controls can drive it. */
function judge({ exposed, capabilityList, rows }) {
  const v = [];
  const extra = exposed.filter(t => !EXPECTED_EXPOSED.includes(t));
  const missing = EXPECTED_EXPOSED.filter(t => !exposed.includes(t));
  if (extra.length) v.push(`extra exposed: ${extra.join(',')}`);
  if (missing.length) v.push(`missing exposed: ${missing.join(',')}`);
  if (new Set(exposed).size !== exposed.length) v.push('duplicate exposed tool');
  for (const t of capabilityList) if (!EXPECTED_CAPABILITY_TOOLS.includes(t)) v.push(`capability list names ${t}`);
  for (const r of rows) {
    if (r.READ_WRITE !== 'WRITE') continue;
    const released = r.EXPOSE_IN_PRODUCT_MCP !== 'NO' || capabilityList.includes(r.TOOL);
    if (released && !['xlsx_execute_task', 'docx_execute_task'].includes(r.TOOL)) v.push(`WRITE tool released: ${r.TOOL}`);
  }
  return v;
}

const live = () => ({ exposed: exposedTools(), capabilityList: [...EXPOSED_CAPABILITY_TOOLS], rows: TOOL_ROWS });

test('EXACT_TOOLSET: exposedTools() = product_status, xlsx_read, docx_read, xlsx_execute_task, docx_execute_task -- nothing else', () => {
  assert.deepEqual(exposedTools(), [...EXPECTED_EXPOSED]);
  assert.deepEqual(judge(live()), []);
});

test('DOCX_WRITE_RELEASED_ONLY_AS_PROPOSED: docx_execute_task serves exactly the accepted DOCX intents; every other routed write capability is not exposed', () => {
  assert.deepEqual(TOOL_ROWS.filter(r => !exposedTools().includes(r.TOOL)).map(r => r.TOOL), [...EXPECTED_WITHHELD]);
  assert.deepEqual(capabilityInventory().filter(r => r.EXPOSE_IN_PRODUCT_MCP !== 'NO').map(r => r.TOOL).sort(), ['docx:accept_all_changes', 'docx:accept_change', 'docx:add_bookmark', 'docx:add_comment_on_match', 'docx:add_endnote', 'docx:add_footnote', 'docx:add_link', 'docx:apply_list', 'docx:define_style', 'docx:delete_chart', 'docx:delete_comment', 'docx:delete_endnote', 'docx:delete_footnote', 'docx:delete_image', 'docx:delete_paragraph', 'docx:delete_shape', 'docx:delete_table_column', 'docx:delete_table_row', 'docx:delete_text_tracked', 'docx:edit_comment', 'docx:edit_endnote', 'docx:edit_footer', 'docx:edit_footnote', 'docx:edit_header', 'docx:format_chart', 'docx:set_chart_data', 'docx:format_table', 'docx:format_table_cell', 'docx:format_table_cell_text', 'docx:format_text', 'docx:group_drawings', 'docx:indent_list_item', 'docx:insert_chart', 'docx:insert_cross_reference', 'docx:insert_image', 'docx:insert_page_break', 'docx:insert_paragraph_after', 'docx:insert_paragraph_before', 'docx:insert_paragraphs', 'docx:insert_section_break', 'docx:insert_shape', 'docx:insert_table', 'docx:insert_table_column_after', 'docx:insert_table_column_before', 'docx:insert_table_row_after', 'docx:insert_table_row_before', 'docx:insert_text_tracked', 'docx:merge_table_cells', 'docx:modify_style', 'docx:move_paragraph_after', 'docx:move_paragraph_before', 'docx:outdent_list_item', 'docx:reject_all_changes', 'docx:reject_change', 'docx:remove_bookmark', 'docx:remove_link', 'docx:remove_list', 'docx:remove_section_break', 'docx:replace_image', 'docx:replace_table_cell', 'docx:replace_text', 'docx:replace_text_tracked', 'docx:reply_comment', 'docx:resize_chart', 'docx:resize_shape', 'docx:resolve_comment', 'docx:rewrite_paragraph', 'docx:set_chart_position', 'docx:set_content_control_value', 'docx:set_core_properties', 'docx:set_group_position', 'docx:set_image_alt_text', 'docx:set_image_position', 'docx:set_image_size', 'docx:set_image_wrap', 'docx:set_image_wrap_distances', 'docx:set_list_level', 'docx:set_list_type', 'docx:set_note_numbering', 'docx:set_numbering', 'docx:set_page_setup', 'docx:set_shape_corner_radius', 'docx:set_shape_fill', 'docx:set_shape_line', 'docx:set_shape_position', 'docx:set_shape_wrap_distances', 'docx:set_table_dimensions', 'docx:set_textbox_layout', 'docx:set_textbox_text', 'docx:set_z_order', 'docx:split_table_cell', 'docx:ungroup_drawing', 'docx:update_table_of_contents'].sort(), 'no other routed write capability is released');
  assert.deepEqual([...EXPOSED_CAPABILITY_TOOLS], [...EXPECTED_CAPABILITY_TOOLS]);
  assert.equal(Object.isFrozen(EXPOSED_CAPABILITY_TOOLS), true);
  assert.deepEqual([...W.DOCX_WRITE_ALLOWLIST], [...DOCX_ALLOWLIST]);
  assert.deepEqual([...ACCEPTED_DOCX_WRITE_ALLOWLIST], [...DOCX_ALLOWLIST]);
});

test('WRITE_RELEASE_GATE: M11.4a.1/2/3 CLOSED, each format\'s handler allowlist is EXACTLY its accepted set', () => {
  assert.deepEqual({ ...WRITE_RELEASE_PRECONDITIONS }, { 'M11.4a.1': 'CLOSED', 'M11.4a.2': 'CLOSED', 'M11.4a.3': 'CLOSED' });
  assert.deepEqual([...ACCEPTED_XLSX_WRITE_ALLOWLIST], [...ALLOWLIST]);
  assert.deepEqual([...W.XLSX_WRITE_ALLOWLIST].sort(), [...ALLOWLIST].sort());
  assert.deepEqual([...W.DOCX_WRITE_ALLOWLIST].sort(), [...DOCX_ALLOWLIST].sort());
  assert.deepEqual(writeReleaseGate(), { ok: true, violations: [] });
  assert.deepEqual(writeReleaseGate({ format: 'xlsx' }), { ok: true, violations: [] });
  assert.deepEqual(writeReleaseGate({ format: 'docx' }), { ok: true, violations: [] });
});

test('the served registry is the exact set (what tools/list carries)', () => {
  const config = { schemaVersion: 2, nextcloud: { url: 'https://nc.example' }, broker: { url: 'http://127.0.0.1:9/api/euro-broker' } };
  assert.deepEqual(Object.keys(buildServerTools({ config, configIdentity: 'fixture' }).tools), [...EXPECTED_EXPOSED]);
});

test('NEG controls: an extra tool, a missing tool, a rogue WRITE tool or a write capability turns the gate red', () => {
  const base = live();
  assert.notDeepEqual(judge({ ...base, exposed: [...base.exposed, 'docx_execute_task'] }), []);
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_read') }), []);
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'xlsx_execute_task') }), []);
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_execute_task') }), []);
  assert.notDeepEqual(judge({ ...base, capabilityList: [...base.capabilityList, 'docx_rogue_tool'] }), []);
  assert.notDeepEqual(judge({ ...base, rows: [...base.rows, { TOOL: 'docx_rogue_write', READ_WRITE: 'WRITE', EXPOSE_IN_PRODUCT_MCP: 'YES' }] }), []);
  assert.notDeepEqual(judge({ ...base, exposed: [...base.exposed, 'xlsx:write_range'] }), []);
});

test('NEG controls: the WRITE release gate fails closed PER FORMAT -- an open milestone withholds both WRITE tools; a bad allowlist withholds only its own format\'s tool', () => {
  const DOCX = [...DOCX_ALLOWLIST];
  const ALL_WRITE_OFF = ['product_status', 'xlsx_read', 'docx_read'];
  const badAll = [
    { preconditions: { ...WRITE_RELEASE_PRECONDITIONS, 'M11.4a.3': 'ACTIVE' }, xlsxAllowlist: ALLOWLIST, docxAllowlist: DOCX },
    { preconditions: { 'M11.4a.1': 'CLOSED', 'M11.4a.2': 'CLOSED' }, xlsxAllowlist: ALLOWLIST, docxAllowlist: DOCX },
  ];
  const badXlsx = [
    { xlsxAllowlist: [...ALLOWLIST, 'clear_print_titles'], docxAllowlist: DOCX }, // clear_print_titles: PARTIAL in the census, not yet accepted
    { xlsxAllowlist: ALLOWLIST.slice(1), docxAllowlist: DOCX },
    { xlsxAllowlist: [...ALLOWLIST.slice(0, ALLOWLIST.length - 1), 'insert_rows'], docxAllowlist: DOCX }, // same size, one duplicate, one missing
  ];
  const badDocx = [
    { xlsxAllowlist: ALLOWLIST, docxAllowlist: [] }, // the BEFORE state: the DOCX tool is withheld, the XLSX tool is NOT
    { xlsxAllowlist: ALLOWLIST, docxAllowlist: [...DOCX, 'insert_paragraph_before'] }, // a widened allowlist
    { xlsxAllowlist: ALLOWLIST, docxAllowlist: ['insert_paragraph_before'] }, // a different intent
    { xlsxAllowlist: ALLOWLIST, docxAllowlist: [DOCX[0], DOCX[0]] }, // a duplicate
  ];
  for (const b of [...badAll, ...badXlsx, ...badDocx]) assert.equal(writeReleaseGate(b).ok, false, JSON.stringify(b));
  assert.equal(writeReleaseGate({ xlsxAllowlist: [...ALLOWLIST].reverse(), docxAllowlist: DOCX }).ok, true, 'order does not matter, membership does');
  // and the served surface obeys it
  // GH #305: document_create is not a WRITE tool (it edits nothing that exists) -- the WRITE gate never withholds it
  // GH #460 U3: neither is docx_render_pdf (a READ tool, no document mutation) -- same exemption
  for (const b of badAll) assert.deepEqual(exposedTools({ writeGate: b }), [...ALL_WRITE_OFF, 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects'], JSON.stringify(b));
  for (const b of badXlsx) assert.deepEqual(exposedTools({ writeGate: b }), [...ALL_WRITE_OFF, 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects'], `a bad XLSX allowlist must not withhold the DOCX tool: ${JSON.stringify(b)}`);
  for (const b of badDocx) assert.deepEqual(exposedTools({ writeGate: b }), [...ALL_WRITE_OFF, 'xlsx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects'], `a bad DOCX allowlist must not withhold the XLSX tool: ${JSON.stringify(b)}`);
});

// GH #461 / #435 U4: the two PDF READ tools are released through ALL three layers (the exposed list, the TOOL_ROWS row, the server registry), and the gate turns RED on an UNREGISTERED tool name
test('GH #461 U4 + GH #462 U3 + GH #436 U3 + GH #437 U3 + GH #438 U3: pdf_render_pages, pdf_page_geometry, pdf_compare_pages, pdf_graphics_inventory, pdf_table_geometry and pdf_chart_semantics are READ tools registered in all three layers; an UNREGISTERED pdf tool name, or a dropped one, turns the gate red', () => {
  const NEW = ['pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects'];
  const built = buildServerTools({ config: { schemaVersion: 2, nextcloud: { url: 'https://nc.example' }, broker: { url: 'http://127.0.0.1:9/api/euro-broker' } }, configIdentity: 'fixture' });
  for (const n of NEW) {
    assert.ok(EXPOSED_CAPABILITY_TOOLS.includes(n), `${n} in EXPOSED_CAPABILITY_TOOLS`);
    const row = TOOL_ROWS.find(r => r.TOOL === n);
    assert.ok(row && row.READ_WRITE === 'READ' && row.EXPOSE_IN_PRODUCT_MCP === 'YES', `${n} has a READ row exposed in the product MCP`);
    assert.ok(exposedTools().includes(n), `${n} is served`);
    assert.ok(built.registry[n] && typeof built.registry[n].handler === 'function' && built.tools[n], `${n} is in the server registry and the served subset`);
  }
  const base = live();
  assert.deepEqual(judge(base), [], 'the live state is green');
  assert.notDeepEqual(judge({ ...base, exposed: [...base.exposed, 'pdf_unregistered_tool'] }), [], 'an unregistered tool name is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'pdf_page_geometry') }), [], 'a dropped tool is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'pdf_render_pages') }), [], 'a dropped tool is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'pdf_compare_pages') }), [], 'a dropped pdf_compare_pages is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'pdf_graphics_inventory') }), [], 'a dropped pdf_graphics_inventory is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'pdf_table_geometry') }), [], 'a dropped pdf_table_geometry is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'pdf_chart_semantics') }), [], 'a dropped pdf_chart_semantics is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_table_render_geometry') }), [], 'a dropped docx_table_render_geometry is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_rendered_objects') }), [], 'a dropped docx_rendered_objects is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_rendered_lines') }), [], 'a dropped docx_rendered_lines is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_reference_map') }), [], 'a dropped docx_reference_map is red');
  assert.notDeepEqual(judge({ ...base, exposed: base.exposed.filter(t => t !== 'docx_effective_fonts') }), [], 'a dropped docx_effective_fonts is red');
});

module.exports = { judge, EXPECTED_EXPOSED, EXPECTED_WITHHELD };
