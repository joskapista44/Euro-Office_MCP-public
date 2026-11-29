'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const D = require('../../src/server/docx-write-tools.cjs');
const W = require('../../src/server/write-tools.cjs');
const T = require('../../src/server/tools.cjs');

/**
 * Release 3 trim (a maintainer, 2026-10-19): the accepted DOCX WRITE allowlist is the 25 LIVE-PASS intents. The eight others stay routed and coded (the _ALL tables) but are not exposed.
 * GH #268d FLIP (this unit, rebased onto the release-4 line after the comments FLIP ad35d011): set_image_size/set_image_wrap move from
 * WITHHELD into RELEASED_EXTRA, their own LIVE PASS already proven (g268dv1 withheld-gate PASS, g268dv2 handler-acceptance MEASURED).
 * GH #376 FLIP (RELEASE-ACCEPTANCE harness docx-edit-delete-comment-product.live.cjs LIVE PASS
 * 9/9): edit_comment, delete_comment move from WITHHELD into RELEASED_EXTRA. Nothing stayed withheld
 * on that line.
 * GH #377 FLIP (U3, RELEASE-ACCEPTANCE harness docx-edit-delete-note-product.live.cjs LIVE PASS
 * 12/12): edit_footnote, edit_endnote, delete_footnote, delete_endnote move from WITHHELD into
 * RELEASED_EXTRA. Nothing stayed withheld on that line either.
 * GH #378 FLIP (U3, RELEASE-ACCEPTANCE harness docx-remove-bookmark-product.live.cjs LIVE PASS
 * 4/4): remove_bookmark moves from WITHHELD into RELEASED_EXTRA. Nothing stays withheld on this
 * line either.
 * GH #380 FLIP (U3, RELEASE-ACCEPTANCE harness test/live/docx-shape-chart-edit-delete-product.live.cjs
 * LIVE PASS 9/9): resize_shape, set_shape_fill, set_shape_corner_radius, set_shape_line, delete_shape, resize_chart, delete_chart
 * move from WITHHELD into RELEASED_EXTRA. Nothing stays withheld on this line either.
 * GH #378 U2b-2 (routed + coded, word /6 Bridge candidate not yet installed anywhere live, the the production host
 * product-level LIVE harness not yet run): remove_link joins WITHHELD -- the first intent withheld
 * again since GH #380's own flip left the set empty.
 * GH #382 U4 (routed + coded, the product-level RELEASE-ACCEPTANCE LIVE harness not yet run):
 * remove_section_break joins WITHHELD alongside remove_link.
 * ALLOWLIST-RELEASE FLIP (2026-11-09, DOCX allowlist-release; RELEASE-ACCEPTANCE harnesses
 * both LIVE PASS: test/live/docx-gh378-remove-link-product.live.cjs 6/6 on production word /6
 * rev6e; test/live/docx-gh382-section-break-removal-product.live.cjs 4/4): remove_link and
 * remove_section_break move from WITHHELD into RELEASED_EXTRA. Nothing stays withheld on this
 * line either.
 * ALLOWLIST-RELEASE FLIP (2026-11-13, the owner "ami kesz azt zarjuk" -- internal tracker):
 * accept_all_changes (GH #472), reject_all_changes (GH #473), insert_text_tracked (GH #474),
 * delete_text_tracked (GH #475), replace_text_tracked (GH #476) move from WITHHELD into
 * RELEASED_EXTRA, each LANDED+DEPLOYED+behaviourally-proven on production word /7 (RELEASE-
 * ACCEPTANCE harnesses: docx-gh472-accept-all-changes-product.live.cjs, docx-gh473-reject-all-
 * changes-product.live.cjs, docx-gh474-insert-text-tracked-product.live.cjs + repeat-probe 5/5,
 * docx-gh475-delete-text-tracked-product.live.cjs + repeat-probe 5/5x2, docx-gh476-replace-
 * text-tracked-product.live.cjs + repeat-probe 5/5 plain + 5/5 bold). accept_change (GH #470)
 * and reject_change (GH #471) STAY WITHHELD, pending their own word /8 Bridge build.
 * ALLOWLIST-RELEASE FLIP (GH #429, internal tracker): set_core_properties moves from UNRELEASED
 * into RELEASED_EXTRA, PROVISIONAL on its own RELEASE-ACCEPTANCE harness (test/live/docx-
 * gh429-core-properties-product.live.cjs) passing before landing -- the harness's first prod /7
 * run found the WRITE round correctly REFUSED_NOT_ALLOWLISTED (expected, since this allowlist
 * had not been widened yet) and surfaced four harness-side fixes, addressed in this same patch;
 * the WRITE round's own LIVE PASS against this widened allowlist has NOT yet been run.
 * ALLOWLIST-RELEASE FLIP (GH #422 v10, RELEASE-ACCEPTANCE harness test/live/docx-gh422-u4-toc-
 * fields-write-product.live.cjs LIVE PASS 6/6 on v9): update_table_of_contents moves from
 * UNRELEASED into RELEASED_EXTRA.
 *
 * ALLOWLIST-RELEASE FLIP (GH #421, parent #370, internal tracker): set_content_control_value
 * moves from UNRELEASED into RELEASED_EXTRA -- checkbox/date/dropdown write confirmed LIVE
 * (prod /7), table-cell L3 masking is partial (top-level cells only, a documented gap).
 *
 * ALLOWLIST-RELEASE FLIP (GH #480 U4b kor6, owner "ami kesz azt zarjuk" --
 * the owner): accept_change (GH #470) and reject_change (GH #471) move from WITHHELD into
 * RELEASED_EXTRA -- the word Bridge condition the ORIGINAL withholding named ("pending their
 * own word /8 Bridge build") is satisfied: the Bridge build landed earlier and the prod runtime
 * is /10 (core/runtime-identity.cjs's DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES already covers
 * /8-/10, unchanged by this unit). RELEASE-ACCEPTANCE: test/live/docx-gh480-u4b-accept-reject-
 * release-acceptance.live.cjs, LIVE PASS through the registered docx_execute_task (identifier on
 * a plain paragraph, stableKey on a table cell, stableKey on a list item, and a retry round on an
 * already-resolved stableKey -> named refusal, never guessed SATISFIED). WITHHELD is now EMPTY --
 * the first time since this file's own GH #378 U2b-2 entry put anything back into it.
 */

const RELEASED_EXTRA = ['insert_table_row_before', 'insert_table_row_after', 'delete_table_row', 'insert_table_column_before', 'insert_table_column_after', 'delete_table_column', 'merge_table_cells', 'split_table_cell', 'format_table', 'format_table_cell', 'set_table_dimensions', 'set_page_setup', 'edit_header', 'edit_footer', 'define_style', 'modify_style', 'set_numbering', 'set_list_type', 'add_footnote', 'add_endnote', 'add_link', 'add_bookmark', 'resolve_comment', 'reply_comment', 'add_comment_on_match', 'set_image_size', 'set_image_wrap', 'set_image_position', 'insert_table', 'insert_section_break', 'insert_page_break', 'insert_image', 'insert_paragraphs', 'insert_shape', 'insert_chart', 'delete_image', 'replace_image', 'edit_comment', 'delete_comment', 'edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote', 'remove_bookmark', 'resize_shape', 'set_shape_fill', 'set_shape_corner_radius', 'set_shape_line', 'set_shape_position', 'set_chart_position', 'set_group_position', 'set_textbox_layout', 'set_textbox_text', 'delete_shape', 'resize_chart', 'delete_chart', 'format_chart', 'set_chart_data', 'group_drawings', 'ungroup_drawing', 'remove_link', 'remove_section_break', 'update_table_of_contents', 'accept_all_changes', 'reject_all_changes', 'insert_text_tracked', 'delete_text_tracked', 'replace_text_tracked', 'set_core_properties', 'set_content_control_value', 'accept_change', 'reject_change', 'set_image_alt_text', 'set_image_wrap_distances', 'set_shape_wrap_distances'];
// GH #480 U4b kor6: WITHHELD is now empty -- accept_change/reject_change (the last two) moved
// into RELEASED_EXTRA above.
const WITHHELD = [];

test('TRIM: the allowlist is exactly the trimmed set and the four tables (both allowlists, published schemas, constraints) are the same ordered list', () => {
  const a = [...W.DOCX_WRITE_ALLOWLIST];
  assert.equal(a.length, 93); // GH #453 D U2: + set_chart_data (previous: 92); // GH #466 U1-G3: + set_chart_position (previous: 90) // GH #466 U1-G5: + set_image_wrap_distances, set_shape_wrap_distances
  for (const i of RELEASED_EXTRA) assert.ok(a.includes(i), i);
  assert.deepEqual([...T.ACCEPTED_DOCX_WRITE_ALLOWLIST], a);
  assert.deepEqual(Object.keys(D.DOCX_STEP_SCHEMAS), a);
  assert.deepEqual(Object.keys(D.DOCX_CONSTRAINTS), a);
});

test('TRIM: WITHHELD is now empty (GH #470/#471 released, GH #480 U4b kor6) -- the _ALL tables still code 76 (routed + coded, published subset = all of it)', () => {
  const routed = D.docxRoutedIntents();
  for (const i of WITHHELD) {
    assert.ok(routed.has(i), `${i} routed`);
    assert.ok(D.DOCX_STEP_SCHEMAS_ALL[i] && D.DOCX_CONSTRAINTS_ALL[i], `${i} still coded`);
    assert.ok(!W.DOCX_WRITE_ALLOWLIST.includes(i) && !T.ACCEPTED_DOCX_WRITE_ALLOWLIST.includes(i), `${i} not allowlisted`);
    assert.equal(D.DOCX_STEP_SCHEMAS[i], undefined, `${i} not published`);
  }
  assert.equal(Object.keys(D.DOCX_STEP_SCHEMAS_ALL).length, 93); // GH #466 U1-G3: + set_chart_position (previous: 90) // GH #466 U1-G5: + the two wrap-distance intents
  // POS. CONTROL that WITHHELD being empty is not a vacuous no-op elsewhere too: accept_change/
  // reject_change ARE now published (the exact opposite of what WITHHELD used to assert about them).
  assert.ok(D.DOCX_STEP_SCHEMAS.accept_change && D.DOCX_STEP_SCHEMAS.reject_change, 'now published');
});

test('TRIM (RED/GREEN): WITHHELD is empty (vacuously true); the POS CONTROL -- a released intent of the same shape -- is NOT refused for the allowlist', async () => {
  for (const intent of WITHHELD) {
    const v = D.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent }] } });
    assert.equal(v.code, 'REFUSED_NOT_ALLOWLISTED', intent);
    assert.equal(v.dispatched, false, intent);
  }
  // POS. CONTROL: a released intent of the same shape is NOT refused for the allowlist
  const ok = D.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'set_page_setup', size: { width: 12240, height: 15840 } }] } });
  assert.notEqual(ok.code, 'REFUSED_NOT_ALLOWLISTED');
});

test('TRIM: the exposure gate passes on the trimmed state and the tool inventory exposes exactly the allowlist', () => {
  assert.deepEqual(T.writeReleaseGate(), { ok: true, violations: [] });
  const exposed = T.capabilityInventory().filter(r => r.EXPOSE_IN_PRODUCT_MCP !== 'NO' && r.TOOL.startsWith('docx:')).map(r => r.TOOL).sort();
  assert.deepEqual(exposed, W.DOCX_WRITE_ALLOWLIST.map(i => `docx:${i}`).sort());
});
