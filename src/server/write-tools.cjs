'use strict';

const { storedVerifyEnvelope, withStoredVerifyRead } = require('./write-stored-verify.cjs');

/**
 * M11.4a.1 -- the product WRITE tool `xlsx_execute_task`: handler + strict schema, WITHHELD (owner decision, Talk
 * owner channel 2026-10-10, after M11.4a.0 DESIGN_ACCEPTED). Design: docs/M11-4A0-WRITE-DESIGN.md; supported shapes and
 * refusal matrix: docs/M11-4A1-WRITE-HANDLER.md.
 *
 *   MCP arguments { fileId, task: { id?, steps: [{ intent, ... }] } }
 *     -> recursive security validation (credential / requester / broker / identity override names, any depth)
 *     -> strict schema (additionalProperties false at every level, one explicit step schema per allowlisted intent)
 *     -> intent class (allowlist | temporary boundary | not allowlisted | cross-format | read operation | unknown)
 *     -> supported-shape constraints + the canonical planner on each step alone (REFUSED_SHAPE)
 *     -> composition: sole-step intents + the canonical planner on the whole task + validatePlan (REFUSED_COMPOSITION)
 *     -> execute(validated)   (M11.4a.2: the process-wide session gate -> browser runtime -> the product driver opened
 *        in WRITE mode -> withSession(xlsxAdapter, createExecutor(task, batch)) -> mapExecutionResult)
 *
 * The task is the canonical executor task `{ id, steps: [{ intent, ... }] }`: this module validates and passes it on,
 * it never translates it into a second operation language. Any refused step refuses the WHOLE task before anything
 * starts: no broker call, no browser, no driver, no executor, no write.
 *
 * Exposure: tools.cjs EXPOSED_CAPABILITY_TOOLS does not name this tool -> it is neither listed nor callable
 * (static exact-set guard). There is no DOCX handler: DOCX_WRITE_ACCEPTED is empty and docx_execute_task stays withheld.
 */

const { xlsxAdapter, liveScope } = require('../adapters/xlsx/adapter.cjs');
const { parseRange, cellsOf, addr, parseCell } = require('../adapters/xlsx/a1.cjs');
const { productDriver, validateReadRequest, readOnce, FORMATS } = require('./read-tools.cjs');
const { cellDiffs, productCells } = require('../adapters/xlsx/stored-content.cjs');
const { withSession } = require('../core/session/lifecycle.cjs');
const { productWriteDriver, warmSessionOptions, awaitKeyRotation } = require('./write-session.cjs');
const { MAX_STEPS, ID, WS_NON_C0, LINK_URL_PATTERN, check, refuse, ROUTE_FIELDS, checkNamesDeep, TASK_SCHEMA_KEYS, FILE_ID, toExecutorTask } = require('./write-contract.cjs');
const { WRITE_ERRORS, BROKER_READ_ONLY, mapOpenFailure, failureOf, applyStoredContentVerify, mapExecutionResult, timingOf } = require('./write-result.cjs');
const { FORMAT_RANGE_RELEASED_KEYS, TEMPORARY_BOUNDARY, STEP_SCHEMAS, CONSTRAINTS, SOLE_STEP, validateWriteRequest, inputSchema } = require('./xlsx-write-contract.cjs');
const { createExecutor } = require('../core/execution/executor.cjs');
const { createBrowserRuntime } = require('./browser-runtime.cjs');
const { createSessionGate } = require('./session-gate.cjs');

// The first WRITE release allowlist -- EXACTLY these six (owner 2026-10-10). Widening it is an owner decision.
// W1a (owner decision 2026-10-13 -- widen with LIVE-PASSed intents, per-intent acceptance, deploy separately
// GO'd): + the 5 intents the M11.4a.0 census (docs/evidence/m11-4a0/census.json) classifies
// ACCEPTED_WRITE (all six evidence axes, incl. FAIL_CLOSED, cited from the M10 regression) -- merge_range,
// sort_range, add_conditional_format, set_print_area, layout_range.
// W1d (owner decision 2026-10-13 -- same widening rule, W1c LIVE fail-closed evidence for the 11 census-PARTIAL
// intents, docs/evidence/w1c-fail-closed-20261013/): + 10 more the regenerated census now classifies
// ACCEPTED_WRITE -- freeze_panes, unfreeze_panes, set_validation, clear_validation, delete_conditional_format,
// clear_filter, clear_print_area, create_sheet, rename_chart, set_chart_axis_title. set_chart_legend is the ONLY
// one of the original 11 that STAYS OUT: its FAIL_CLOSED_EVIDENCE is now current, but PRESERVATION_EVIDENCE is
// still NONE_FOUND (the xo04 harness never cites L3/preservationVerification) -- named, not silently done.
// GH #106 (owner decision 2026-10-14): + clear_range (CONTENT only -- number format, fill and bold
// kept, M6 W1b), the census' last missing axis (FAIL_CLOSED_EVIDENCE) supplied by the W1e LIVE run
// (docs/evidence/w1e-clear-range-fail-closed-20261014/). It is the one released way to empty a cell (a merge over a
// non-blank member is refused as data loss, and write_range takes no empty string).
// X-O04/11 (owner decision "B", internal tracker): + set_chart_style -- but NOT the whole intent.
// charts.cjs's set_chart_style carries EIGHT internal targets; only TWO are released here (CONSTRAINTS.
// set_chart_style refuses the other six, named): `marker` (seriesIndex, fill?/outline?, scatter+lineNormal
// series only) and `gridlines` (axis: 'vertical'|'horizontal', outline required, no fill). The other six
// (plotArea/title/legend/chart/series/dataPoint) stay WRITE_ONLY and internal -- this release is scoped to
// what the X-O04/10 DS Bridge /11 READ makes verifiable (classifyStyle reads-and-compares, never
// semanticsNotProven, for these two), not to writing style in general.
// X-O05/3 (internal tracker; reviewed and accepted): + two more set_chart_style targets, same
// release scope (DS Bridge /12 makes them verifiable, same as marker/gridlines on /11) --
// `gapOverlap` (gapWidth 0..500 and/or overlap -100..100, bar charts only) and `seriesOrder`
// (order: the WHOLE series-order permutation in one call, never a single {seriesIndex, order}
// pair -- the product allows only one chart-style write per task, so a per-series shape could
// never implement a two-series swap).
// X-O07/4b (internal tracker): + copy_chart -- charts.cjs's own "recreation" implementation
// (type/series/title/legend/axis-titles read from the source, recreated via the SAME AddChart+
// SetName+SetTitle sequence set_chart's own lower() already uses). The six write-only style
// targets and the four Bridge-verifiable style targets (marker/gridlines/gapOverlap/
// seriesOrder) are NEVER copied in v1 -- always named in the receipt's semanticsNotProven, never
// silently dropped (charts.cjs's own COPY_CHART_ALWAYS_OMITTED). GH #302 G6: the data labels ARE copied (chart level +
// every POINT label, charts.cjs copyLabelPlan); what cannot be is named per copy. Cross-sheet copy is attempted
// but UNMEASURED on this DS engine (charts.cjs's own classifyCopy/lower header comment).
// L-04 (owner decision 2026-10-14, inventory row L-04): + insert_columns / delete_columns -- the structure family (structure.cjs) already
// routes all four row / column intents; insert_rows / delete_rows were released first, the column pair follows the SAME anchor protocol
// (anchor { row, value }: the value of that row's cell in the column that is at `at` NOW for an insert, at `at + count` for a delete).
// Released ONLY for the shapes the LIVE measurement on the prod DS found writable (docs/L04-COLUMNS-RELEASE-20261015.md): a column or a
// run of columns, formulas on the sheet and on other sheets re-pointed, a merge grown / clipped, a styled cell moved with its column.
// The family's own FAIL_CLOSED answers pass through NAMED and are part of the release, not defects: a delete that a formula reaches into
// (xlsx-structure-delete-referenced-by-formulas), a delete of a merge's first column (xlsx-structure-merge-top-left-deleted), a sheet
// carrying a chart (xlsx-observation-truncated) and a cut at the sheet's far edge (xlsx-observation-truncated).
// L-05 (owner decision 2026-10-15, inventory row L-05): + delete_sheet -- census ACCEPTED_WRITE (sheets.cjs). Released for the shapes the LIVE
// measurement on the prod DS found writable (an empty sheet, a sheet with data, a sheet with a chart; the retry is SATISFIED with 0 dispatch; an absent
// sheet is SATISFIED too). The family's own refusal passes through NAMED: a sheet a formula elsewhere names (xlsx-delete-sheet-referenced-by-formulas).
// L-05/2: + move_sheet -- census ACCEPTED_WRITE once the LIVE measurement named its refusals (a sheet relative to itself, an absent reference sheet; docs/evidence/
// l05-sheets-fail-closed-20261015). copy_sheet is NOT part of this release (the owner-accepted B03 boundary).
// L-07 (owner decision L-07): + set_chart (create: bar, lineNormal, area, pie, doughnut, radar, stock; orientation columns / rows) and set_chart_legend (bottom, top, left,
// right, none) -- released for the shapes the LIVE measurement on the prod DS found writable (docs/evidence/l07-charts-fail-closed-20261015); a chart of that name with
// ANOTHER identity (xlsx-chart-exists-with-another-identity), a missing chart (xlsx-chart-not-found), a closed type (scatter) and a one-column range pass through refused, named.
// The style targets (set_chart_style) are NOT part of this release.
// L-05/3 (owner decision 2026-10-15): + copy_sheet -- the B03 TEMPORARY_RC_BOUNDARY is lifted. The write path is the DS Bridge WRITE worksheet.copy/v1
// (the B03 direct internals were removed, M11.5c.4/5), served on the runtimes /8 .. /12 (XLSX_B03_BRIDGE_WRITE_RUNTIME_IDS: the handler is byte-identical on each, pinned by
// b03-write-handler-identity.test.cjs). Released for the shapes the LIVE measurement found writable (a sheet with values + formulas copied to a new name; a retry SATISFIED / 0).
// The family's refusals pass through NAMED: a target name that exists and differs (xlsx-copy-target-exists-and-differs), a source hosting an image / shape, a pivot, a quoted
// name, a runtime the Bridge write is not proven on (xlsx-copy-bridge-write-runtime-not-proven).
// L-06 (owner decision L-06): + copy_range -- released for the shapes the LIVE measurement on the prod DS found writable (docs/evidence/l06-range-copy-fail-closed-20261015): values,
// formulas (translated by the planner, written explicitly after the editor's Copy: the SAVED copy of a formula carried the source's literal text otherwise), formats on the SAME
// sheet; ANOTHER sheet gets the typed values and the translated formulas WITHOUT the editor's Copy (a delayed Copy state overwrote the formulas at the next save), so the cell
// FORMAT does not travel there -- named in the receipt (semanticsNotProven 'cross-sheet-copy-format-not-carried'), never silent. The refusals pass through named: an overlap on
// the same sheet, an occupied target, a merged cell, a formula that leaves the sheet, a source or target block a chart / dependent reaches.
// L-06/b (owner decision, zero 2026-10-15): + move_range -- the caller NEVER supplies `expect`; classify() builds it itself, from
// its OWN fresh read, directly before dispatch (the SAME session the write uses -- range.cjs's own classify()/moveExpectation).
// A blank source (any state that looks already-moved, including a genuine retry) therefore has nothing to build a fresh
// expectation FROM, and is refused named (xlsx-move-already-applied-not-provable), 0/0, BEFORE even checking the target --
// v1 never attempts to verify a retry's target content, and never dispatches a second Cut.
// X-O07/3 (internal tracker; X-O07/2 LIVE MEASURED and reviewed): + delete_chart -- a NEW intent
// (not a set_chart_style target), the same release scope convention: the DS Bridge /13 WRITE
// (chart.drawing.delete.write/v1) makes it verifiable the same way the bridge-backed style
// targets are. Idempotent on retry (an already-absent name is SATISFIED); an ambiguous name
// FAIL_CLOSED, never a guess (X-O07/1 LIVE MEASURED: the handler itself refuses the same way).
// X-O05/5-C (internal tracker; X-O05/5-B round 7b+8d+8k+8m+8q LIVE MEASURED, reviewed and
// accepted): + two more set_chart_style targets -- `markerSymbol` (seriesIndex, symbol? one of
// the 10 ECMA-376 ST_MarkerStyle names this build measured / size? 2..72, scatter+lineNormal
// only -- the SAME scope the already-released `marker` fill/outline target uses) and `lineStyle`
// (seriesIndex, dash? one of the 11 ECMA-376 ST_PresetLineDashVal names / smooth? boolean,
// bar+lineNormal only -- R8q's own LIVE-measured scope). UNLIKE marker(fill/outline)/gridlines/
// gapOverlap/seriesOrder, BOTH are WRITE-ONLY (no DS Bridge READ exists for either field) -- the
// SAME six-original-target discipline: never SATISFIED on retry, always named in the receipt's
// semanticsNotProven (charts.cjs's own styleNotProven), served ONLY on DS /15 (B24, /15-ONLY --
// UNLIKE every other Bxx-WRITE family here, no earlier runtime carries either capability).
// GH #346 AUTO-REPAIR Egyseg 3 (see docs/GH346-DPT-AUTO-REPAIR-DESIGN-20261104.md Dontesi pont
// 5): + `dataPoint`, the ONE target the
// X-O04/11 comment above named as staying "WRITE_ONLY and internal" -- SUPERSEDED for this one
// target only (plotArea/title/legend/chart/series stay write-only/internal, unchanged). The
// idx-correct Bridge write chart.series.dataPoint.style.write/v1 (B29, /27-ONLY, Egyseg 2,
// landed `fbb08b5b`) replaces the position-based public setter entirely (GH #346's own root
// cause: the engine's own SetDataPointFill/SetDataPointOutLine address `oSeries.dPt` by ARRAY
// POSITION, never by idx). UNLIKE markerSymbol/lineStyle above, `dataPoint` IS read-and-compare
// verifiable (chart.series.style.read/v1's own /27+ `effective`/`duplicated` fields, Egyseg 1) --
// never semanticsNotProven, same as marker/gridlines/gapOverlap/seriesOrder.
const { XLSX_WRITE_ALLOWLIST } = require('./xlsx-write-allowlist.cjs');
// GH #228 (RELEASED, owner GO 2026-10-19 -- docs/GH228-DOCX-WRITE-RELEASE-GATE-PROPOSAL.md): the DOCX WRITE allowlist is exactly
// rewrite_paragraph. It is mirrored by tools.cjs's ACCEPTED_DOCX_WRITE_ALLOWLIST, and the per-format release gate withholds
// docx_execute_task (never xlsx_execute_task) if the two ever differ. BEFORE the owner's GO this list is `[]`.
const { DOCX_WRITE_ALLOWLIST } = require('./docx-write-allowlist.cjs'); // GH488 U2 (parent #370/#426): + set_image_alt_text, dispatched through the word /11 Document Server Bridge (docx.image.docPr.altTitle.write/v1, no public-API path, GH #426 U1 LIVE CONFIRMED) -- provisional on the Bridge candidate being proven on a runtime (DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_ENTRIES starts empty; refuses gh488-image-alttitle-write-runtime-not-proven until then); see capabilities.cjs's own entry for the full evidence. GH #229/#230/#231: + format_text; GH #233: + the two insert intents; GH #234: + delete_paragraph; GH #235: + the two move intents; GH #236: + apply_list, set_list_level (set_list_type WITHHELD: on a shared numbering it ends DISPATCHED_OUTCOME_UNKNOWN and the DS persists the unsaved edit -- LIVE g236v1 ROUND6 + guncprobe, 2026-10-19); GH #237: + indent_list_item, outdent_list_item, remove_list; GH #249: + replace_table_cell // RELEASE 3 TRIM (2026-10-19) withheld these eight pending their own LIVE PASS; all eight are since RE-ADDED, each on its own LIVE PASS: define_style (GH #264, g3tri gh264), modify_style (GH #265, g3tri gh265), set_numbering (GH #248, g3tri gh248), set_list_type (GH #236b, g3tri gh236b), add_footnote + add_endnote (GH #267 B, g267v2 incl. R6 through the released handler), add_link (GH #266, release 3, g266v2), add_bookmark (GH #266, release 4, g266v3 ROUND8/8B) -- release 4: + resolve_comment, reply_comment, add_comment_on_match (GH #269c/#269d/#269e; handler LIVE PASS g269cv2 / g269dv1 / g269ev1) -- GH #308: + insert_table, added under the standing DOCX WRITE release GO (an allowlist entry is provisional on its own RELEASE-ACCEPTANCE harness passing before landing) -- *** the probe behind this candidate had its own LIVE PASS, but the RELEASE-ACCEPTANCE harness (test/live/docx-gh308-insert-table-product.live.cjs) has NOT been run by its author *** -- GH #313: + insert_section_break, added under the same standing DOCX WRITE release GO (an allowlist entry is provisional on its own RELEASE-ACCEPTANCE harness passing before landing) -- *** the probe behind this candidate had its own LIVE PASS, but the RELEASE-ACCEPTANCE harness (test/live/docx-gh313-insert-section-break-product.live.cjs) has NOT been run by its author *** -- GH #306: + insert_image -- its own RELEASE-ACCEPTANCE harness (test/live/docx-gh306-insert-image-product.live.cjs) has SINCE been run, LIVE PASS 5/5, LANDED (main 9094cb5c1, deployed 1.1.0-9094cb5c1a84) -- GH #322: + insert_paragraphs, added under the same standing DOCX WRITE release GO (provisional on its own RELEASE-ACCEPTANCE harness passing before landing) -- *** the probe behind this candidate had its own LIVE PASS (commit 48afe5074, routes A/B/C), but the RELEASE-ACCEPTANCE harness has NOT yet been written/run *** -- GH #309: + insert_shape under the same standing GO (probe rounds 1+2 LIVE PASS; its RELEASE-ACCEPTANCE harness docx-gh309-insert-shape-product.live.cjs LIVE PASS 6/6, gh271 insert_shape round PASS) -- GH #376: + edit_comment, delete_comment (RELEASE-ACCEPTANCE harness docx-edit-delete-comment-product.live.cjs LIVE PASS 9/9) -- GH #377: + edit_footnote, edit_endnote, delete_footnote, delete_endnote (RELEASE-ACCEPTANCE harness docx-edit-delete-note-product.live.cjs LIVE PASS 12/12) -- GH #378: + remove_bookmark (RELEASE-ACCEPTANCE harness docx-remove-bookmark-product.live.cjs LIVE PASS 4/4) -- GH #380: + resize_shape, set_shape_fill, set_shape_line, delete_shape, resize_chart, delete_chart (RELEASE-ACCEPTANCE harness test/live/docx-shape-chart-edit-delete-product.live.cjs LIVE PASS 9/9) -- GH #378: + remove_link (word /6 only, DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS; RELEASE-ACCEPTANCE harness test/live/docx-gh378-remove-link-product.live.cjs LIVE PASS 6/6 on production word /6 rev6e, docs/evidence/gh378-remove-link-20261109/prod-word6-remove-link-v6-six-rounds-pass.json) -- GH #382: + remove_section_break (RELEASE-ACCEPTANCE harness test/live/docx-gh382-section-break-removal-product.live.cjs LIVE PASS 4/4, docs/evidence/gh382-section-break-removal-20261109/u6-remove-section-break-four-rounds-pass.json) -- GH #422: + update_table_of_contents (RELEASE-ACCEPTANCE harness test/live/docx-gh422-u4-toc-fields-write-product.live.cjs LIVE PASS 6/6 on v9, docs/evidence/gh422-docx-fields-toc-20261110/u4-table-of-contents-write-v9-6rounds-pass.json). Named boundaries: exactly ONE identifiable built-in TOC (document.toc, a content control's own docPartObj/docPartGallery marker, NEVER inferred from PAGEREF text); L1 requires the TOC's own entries to reflect the CURRENT heading set, in order (tocEntryHeadingText strips the trailing CRLF + tab-and-page-number before comparing), AND every block outside the TOC (the inventory's own per-block, text-based `toc` marker, EXACT equality against that SAME reduced form, with the heading block itself excluded STRUCTURALLY, never by content, since its own reduced text legitimately equals an entry's too) unchanged; a document with no identifiable TOC refuses toc-not-identifiable rather than building a new one. NOT in scope: TOC creation, TOC style/options change, multi-TOC documents (the detector returns the FIRST content control exposing the marker). -- owner decision (2026-11-13, "release what is done, one at a time"): +5 Track Changes intents, each LANDED+DEPLOYED+behaviourally-proven on production word /7: accept_all_changes (GH #472, test/live/docx-gh472-accept-all-changes-product.live.cjs LIVE PASS, docs/evidence/gh472-accept-all-20261112/live-prod-ds7-accept-all-changes.json), reject_all_changes (GH #473, test/live/docx-gh473-reject-all-changes-product.live.cjs LIVE PASS, docs/evidence/gh473-reject-all-20261112/live-prod-ds7-reject-all-changes.json), insert_text_tracked (GH #474, test/live/docx-gh474-insert-text-tracked-product.live.cjs + repeat-probe 5/5, docs/evidence/gh474-insert-tracked-20261113/live-prod-ds7-insert-text-tracked-v11-repeat5.json), delete_text_tracked (GH #475, test/live/docx-gh475-delete-text-tracked-product.live.cjs + repeat-probe 5/5x2, docs/evidence/gh475-delete-tracked-20261113/live-prod-ds7-delete-text-tracked-v2-repeat5x2.json), replace_text_tracked (GH #476, test/live/docx-gh476-replace-text-tracked-product.live.cjs + repeat-probe 5/5 plain + 5/5 bold, docs/evidence/gh476-replace-tracked-20261113/live-prod-ds7-replace-text-tracked-repeat5x2.json) -- accept_change/reject_change (GH #470/#471) STAY WITHHELD, pending their own word /8 Bridge -- GH #429: + set_core_properties, added under the same standing DOCX WRITE release GO -- provisional on its own RELEASE-ACCEPTANCE harness (test/live/docx-gh429-core-properties-product.live.cjs) passing before landing; the harness's first prod /7 run found the WRITE round correctly REFUSED_NOT_ALLOWLISTED (the allowlist had not been widened yet) and surfaced four harness-side fixes, addressed in this same patch -- the WRITE round's own LIVE PASS against this WIDENED allowlist has NOT yet been run; a RE-RUN is the next step after this patch lands -- GH #421: + set_content_control_value, added under the same standing DOCX WRITE release GO -- checkbox, date, AND dropdown write all confirmed LIVE (the J2 primitive, round 2); provisional on its own RELEASE-ACCEPTANCE harness (test/live/docx-gh421-content-control-value-product.live.cjs) passing before landing -- GH #430: + set_note_numbering, added UNCONDITIONALLY refused (GH #412 LIVE CONFIRMED: zero public footnote/endnote-numbering setter on ApiDocument or ApiSection, at either level) -- GH #481 U2: that refusal is LIFTED; the write now dispatches through the word /10 Document Server Bridge (docx.notes.numbering.write/v1, the measured INTERNAL path, GH #481 U1-U1d, docs/evidence/gh481-u1-note-numbering-write-path-20261121/) -- provisional on the Bridge candidate actually being deployed and proven on a runtime (DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_ENTRIES starts empty; prod /7 refuses gh481-notes-numbering-write-runtime-not-proven until then); see capabilities.cjs's own entry for the full evidence -- GH #490: + replace_text (document-wide, literal, non-tracked find/replace -- a genuinely new capability, no source intent), added under the same standing DOCX WRITE release GO; the engine mechanism is LIVE PASS on all four probed cases (GH #490 U1c-U1f FINAL PASS -- SETUP fix, paragraph-scoped exactRange with a per-call maxPad, mirroring the already-landed text.cjs/paragraph-lookup.cjs primitives), but its own RELEASE-ACCEPTANCE harness (test/live/docx-gh490-replace-text-product.live.cjs) has NOT yet been run by its assigned reviewer -- provisional on that run passing before landing. Removes the GH #391 U2 UNKNOWN_INTENT_HINTS.replace_text ergonomic hint (docx-write-tools.cjs), which is now dead code once this intent resolves on the allowlist -- GH #480 U4b kor6 (owner "ami kesz azt zarjuk", owner decision 2026-11-13): + accept_change, reject_change (GH #470/#471), withheld since 9b6a7b2b pending the word Bridge /8 -- the prod runtime is /10 since (GH #479 zaro komment, 2026-11-21), DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES already covers /8-/10 unchanged; RELEASE-ACCEPTANCE harness test/live/docx-gh480-u4b-accept-reject-release-acceptance.live.cjs, LIVE PASS through the registered docx_execute_task (identifier on a plain paragraph + stableKey on a table cell + stableKey on a list item + a retry round on an already-resolved stableKey -> named refusal, never guessed SATISFIED)
/**
 * GH #76 MODEL 1 (owner decision 2026-10-18): the EXPECTED post-state for the stored-content verify,
 * derived from the task's own write_range steps -- the dominant family in the design's intent->read
 * mapping (docs/GH76-VERIFY-STORED-CONTENT-OPTION-DESIGN.md section 6). Every OTHER intent in the task
 * is named in `notProven`, never guessed at: this is the one family this unit implements a comparator
 * for, not a generic comparator for all 56 write intents. A typed value this unit does not itself
 * decode (anything but a plain string/number/{text}) is likewise named, not silently treated as
 * verified. { bySheet: { sheet: { ref: {value?, formula?, text?} } }, notProven: [...] }
 */
function expectedCellsFromSteps(task) {
  const bySheet = {};
  const notProven = [];
  for (const step of (task && task.steps) || []) {
    if (step.intent !== 'write_range') { notProven.push(`${step.intent}-verify-not-implemented`); continue; }
    const g = parseRange(step.range);
    if (!g) continue; // already refused pre-dispatch (validateWriteRequest) -- defensive only
    const addresses = cellsOf(g);
    const vals = step.values;
    const fs = step.formulas;
    const sheetMap = bySheet[step.sheet] || (bySheet[step.sheet] = {});
    for (let r = 0; r < g.rows; r += 1) {
      for (let c = 0; c < g.cols; c += 1) {
        const a = addresses[r * g.cols + c];
        const f = fs ? fs[r][c] : null;
        const v = vals ? vals[r][c] : null;
        if (f !== null && f !== undefined) { sheetMap[a] = { formula: f }; continue; }
        if (v === null || v === undefined) continue;
        if (typeof v === 'number' || typeof v === 'string') { sheetMap[a] = { value: v }; continue; }
        if (v && typeof v === 'object' && typeof v.text === 'string') { sheetMap[a] = { value: v.text, text: true }; continue; }
        notProven.push(`write_range-typed-value-not-verified:${step.sheet}!${a}`);
      }
    }
  }
  return { bySheet, notProven };
}

/** One A1 range string covering every ref in `refs` on one sheet (a bounding box -- read_range takes one range, not a scattered cell list). */
function rangeCovering(refs) {
  const cells = refs.map(parseCell).filter(Boolean);
  const c1 = Math.min(...cells.map(x => x.c));
  const c2 = Math.max(...cells.map(x => x.c));
  const r1 = Math.min(...cells.map(x => x.r));
  const r2 = Math.max(...cells.map(x => x.r));
  return c1 === c2 && r1 === r2 ? addr(c1, r1) : `${addr(c1, r1)}:${addr(c2, r2)}`;
}

/**
 * GH #76 MODEL 1 (owner decision 2026-10-18): the optional post-close stored-content verify. Called
 * AFTER the write's own session has already closed (section 2a: never while held) and with its own,
 * separate lease on the SAME shared gate (section 2b: a second, independent driver, never registered
 * with the #100 registry). Returns the `persistence.storedContent` object to merge into the receipt,
 * or `null` when verification was not requested at all -- then the field stays entirely absent
 * (section 1: "no behavior change at all" for a call that does not opt in).
 */
async function runStoredContentVerify({ v, r, preKey, configSource, createDriver, loadPlaywright, gate, now = Date.now, keyRotation = {}, timeoutMs, commandTimeoutMs }) {
  if (v.task.verifyStoredContent !== true) return null;
  const { unresolved, resolved } = storedVerifyEnvelope(r);
  // requested, but nothing was saved under a confirmed forceSave (a failed write, or a write-free SATISFIED retry):
  // there is no new stored version to verify -- named, never VERIFIED and never a MISMATCH
  // GH #513: an OPEN_FAILED receipt carries no persistence object at all -- read it guarded, so this is NOT_APPLICABLE and not a TypeError
  const savedState = r.persistence ? r.persistence.state : undefined;
  if (savedState !== 'FORCESAVE_CONFIRMED') return unresolved('NOT_APPLICABLE', `no-confirmed-save:${savedState || 'none'}`, 0);
  const t0 = now();
  const { bySheet, notProven: skipped } = expectedCellsFromSteps(v.task);
  const sheets = Object.keys(bySheet);
  if (sheets.length === 0) return unresolved('UNCERTAIN', 'read-incomplete', now() - t0, skipped);
  const rotation = await awaitKeyRotation(configSource, v.fileId, preKey, keyRotation);
  if (!rotation.rotated) return unresolved('UNCERTAIN', 'key-not-rotated', now() - t0, skipped);
  const verification = await withStoredVerifyRead({
    format: 'xlsx', fileId: v.fileId, configSource, createDriver, loadPlaywright, gate, now, timeoutMs, commandTimeoutMs,
    read: async driver => {
      const results = []; let incomplete = false;
      for (const sheet of sheets) {
        const vr = validateReadRequest('xlsx', { fileId: v.fileId, operation: 'read_range', sheet, range: rangeCovering(Object.keys(bySheet[sheet])) });
        if (!vr.ok) { incomplete = true; continue; }
        const out = await readOnce(FORMATS.xlsx, driver, vr, 'xlsx');
        if (!out.ok) { incomplete = true; continue; }
        results.push(out);
      }
      return { results, incomplete };
    },
  });
  if (!verification.opened) return unresolved('UNCERTAIN', 'open-failed', verification.at - t0, skipped);
  const { results, incomplete } = verification.value;
  const overheadMs = now() - t0;
  if (incomplete || results.length === 0) return unresolved('UNCERTAIN', 'read-incomplete', overheadMs, skipped);
  const pc = productCells(results);
  const diffs = [];
  for (const sheet of sheets) for (const [ref, expected] of Object.entries(bySheet[sheet])) diffs.push(...cellDiffs(ref, expected, pc[ref], 'product'));
  if (diffs.length) return resolved('MISMATCH', overheadMs, skipped, diffs);
  return resolved('VERIFIED', overheadMs, skipped);
}

/**
 * createWriteExecution({ configSource, browsersPath, gate, runtime, loadPlaywright, createDriver, session }) -> execute(v)
 *   the process-wide session gate (MAX_ACTIVE_SESSIONS_PER_PROCESS=1, shared with the READ tools) -> BUSY, no queue
 *   -> browser runtime check -> BROWSER_RUNTIME_UNAVAILABLE
 *   -> the product driver (broker configSource only) opened in WRITE mode
 *   -> withSession(xlsxAdapter, createExecutor(task, batch)): the canonical lifecycle, executor, verification and
 *      persistence barrier -- nothing here decides APPLIED, saves or retries
 *   -> mapExecutionResult; the lease is released on every exit.
 * `runtime` / `loadPlaywright` / `createDriver` / `session` (the lifecycle's own ready / persistence / now options) are
 * test seams; the product default is the configured browser runtime and productDriver.
 */
function createWriteExecution({ configSource, browsersPath, gate = createSessionGate(), runtime = null, loadPlaywright = null, createDriver = productDriver, session = {}, onTiming = null, reuse = null, timeoutMs, commandTimeoutMs } = {}) {
  const rt = runtime || (loadPlaywright ? { check: () => ({ ok: true }), load: loadPlaywright } : createBrowserRuntime({ browsersPath }));
  return async function execute(v) {
    const verifying = v.task.verifyStoredContent === true;
    const lease = gate.tryEnter();
    if (!lease) return Object.freeze({ ok: false, stage: 'ADMISSION', code: 'BUSY', reason: `an editor session is active (MAX_ACTIVE_SESSIONS_PER_PROCESS=${gate.max}); retry after it closes`, dispatched: false });
    let r; let preKey = null;
    try {
      const ready = rt.check();
      if (!ready.ok) return { ok: false, stage: 'RUNTIME', code: ready.code || 'BROWSER_RUNTIME_UNAVAILABLE', reason: ready.detail, dispatched: false };
      // GH #76 MODEL 1: a verifying call never offers or takes a warm session (design section 2a) -- a second,
      // independent driver for the SAME file would race the #100 registry's one-held-session invariant.
      if (verifying && configSource && typeof configSource.getEditorConfig === 'function') {
        try { const cfg = await configSource.getEditorConfig({ fileId: v.fileId, operation: 'WRITE' }); preKey = cfg && cfg.document ? cfg.document.key : null; } catch { preKey = null; }
      }
      const driver = productWriteDriver(createDriver('xlsx', { configSource, loadPlaywright: rt.load, timeoutMs, commandTimeoutMs }));
      lease.track(driver);
      const warm = verifying ? null : warmSessionOptions(reuse, configSource, v.fileId, lease);
      const options = { driver, fileId: v.fileId, ...(warm ? { reuse: warm } : {}), ...(session.ready ? { ready: session.ready } : {}), ...(session.persistence ? { persistence: session.persistence } : {}), ...(session.now ? { now: session.now } : {}) };
      const final = await withSession(options, xlsxAdapter, createExecutor(v.task, { strategy: 'batch', observation: { live: liveScope(v.task) } }));
      // GH #76: a timing hook must never change the answer -- it is called after the result exists and its failure is swallowed
      if (onTiming) { try { onTiming(timingOf(final, v)); } catch { /* the log is best-effort */ } }
      r = mapExecutionResult(final, v);
    } finally {
      lease.release();
    }
    // GH #76 MODEL 1: the verify opens its OWN, separate lease on the SAME gate, AFTER the write's session has
    // already closed (design section 2) -- never two sessions on the same file at once.
    const sv = await runStoredContentVerify({ v, r, preKey, configSource, createDriver, loadPlaywright: rt.load, gate, timeoutMs, commandTimeoutMs, ...(session.keyRotation ? { keyRotation: session.keyRotation } : {}) });
    return applyStoredContentVerify(r, sv);
  };
}

/** createWriteTool('xlsx', { execute, ...createWriteExecution options }) -> { description, inputSchema, handler(args) }. */
function createWriteTool(format, { execute = null, ...wiring } = {}) {
  if (format !== 'xlsx') throw new TypeError(`no WRITE handler for ${String(format)} (DOCX_WRITE_ACCEPTED is empty)`);
  const run = execute || createWriteExecution(wiring);
  return {
    description: `XLSX WRITE task on a Nextcloud file as the calling requester (own credential via the broker): the canonical task { id?, steps }, run by the canonical executor and persisted with a confirmed forcesave. Supported intents: ${XLSX_WRITE_ALLOWLIST.join(', ')}; any other intent or shape is refused before dispatch. Most structural intents (insert/delete rows or columns, and the other identity-changing intents) must be the only step of their task; delete_rows is the one exception and may repeat, provided every step of the task is delete_rows -- give each repeat's at/anchor/witness in the coordinates that will be current once the task's OWN earlier steps have already run, not the task's starting coordinates. delete_rows / delete_columns require a witness beside the anchor: anchor = the value of the first SURVIVING row/column (now at at + count), witness = the value of the first REMOVED row/column (now at at), same { column|row, value } shape; a sheet that already reads as deleted is refused (xlsx-structure-delete-prior-execution-unprovable), never reported as done. delete_cells likewise requires a witness: anchor = the first SURVIVING cell just past the block, witness = the first REMOVED cell (the block's first row for shift up / first column for shift left), both in a lane within the block's band.`,
    inputSchema: inputSchema(),
    async handler(args) {
      const v = validateWriteRequest(args);
      if (!v.ok) return v;
      return run(v);
    },
  };
}

module.exports = {
  XLSX_WRITE_ALLOWLIST, DOCX_WRITE_ALLOWLIST, TEMPORARY_BOUNDARY, STEP_SCHEMAS, CONSTRAINTS, SOLE_STEP, MAX_STEPS,
  ROUTE_FIELDS, WRITE_ERRORS, BROKER_READ_ONLY, validateWriteRequest, toExecutorTask, inputSchema, mapExecutionResult,
  mapOpenFailure, createWriteTool, createWriteExecution, productWriteDriver, checkNamesDeep, failureOf, FORMAT_RANGE_RELEASED_KEYS, timingOf,
  // GH #219 2/2 (DOCX WRITE contract): format-neutral primitives, reused as-is by src/server/docx-write-tools.cjs --
  // no behaviour change to any existing xlsx caller (both already existed as module-local functions).
  check, refuse, FILE_ID, ID, TASK_SCHEMA_KEYS, LINK_URL_PATTERN, WS_NON_C0,
  // GH #220 1/2 (DOCX WRITE lifecycle): warmSessionOptions is the GH #100 U4b wiring itself -- a format-neutral
  // function of (reuse, configSource, fileId, lease) only, already used unchanged above for the xlsx path.
  // Exporting it changes nothing here; it lets docx-write-tools.cjs build the SAME warm-session options object
  // from its OWN `reuse` wiring parameter instead of re-implementing the key/registry/fetchFreshKey closure.
  warmSessionOptions,
  // GH #76 MODEL 1 DOCX port (owner decision "A", the owner channel, 2026-10-19 -- the GH #76 1:1 port to
  // docx_execute_task, NOT the uncertain-branch extension): both
  // `awaitKeyRotation` and `applyStoredContentVerify` are already format-neutral (configSource.getEditorConfig
  // / a plain persistence-object merge, neither touches xlsx vs docx) -- exporting them lets
  // docx-write-tools.cjs's own `runDocxStoredContentVerify` reuse the SAME polling rule and the SAME receipt-
  // merge function, not a second implementation of either.
  awaitKeyRotation, applyStoredContentVerify,
};
