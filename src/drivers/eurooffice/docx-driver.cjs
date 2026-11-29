'use strict';

const { startConfigHost, readDsOpenState, openWaitFailureDetail, attachOpenDiagnostics, buildOpenDiagnostics, runOpenWithShortRetry } = require('./config-host.cjs');
const { observePage, settleSaveAck, dsIdentity, confirmForceSave, closeResult } = require('./save-ack.cjs');
const { defaultWait } = require('../../core/session/open.cjs');
const { ACCEPTED_RUNTIMES, DOCX_B18_BRIDGE_WRITE_RUNTIME_ENTRIES, DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS,
  DOCX_B21_BRIDGE_READ_RUNTIME_ENTRIES, DOCX_B21_BRIDGE_READ_RUNTIME_IDS, DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_ENTRIES, DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS,
  DOCX_GH293L7_BRIDGE_RUNTIME_ENTRIES, DOCX_GH293L7_BRIDGE_RUNTIME_IDS, DOCX_GH378_BRIDGE_WRITE_RUNTIME_ENTRIES, DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS,
  DOCX_GH486_U2B_NOTE_SAFE_REMOVE_RUNTIME_ENTRIES, DOCX_GH486_U2B_NOTE_SAFE_REMOVE_RUNTIME_IDS,
  DOCX_GH486_U2A_FIELD_REMOVE_RUNTIME_ENTRIES, DOCX_GH486_U2A_FIELD_REMOVE_RUNTIME_IDS,
  DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_ENTRIES, DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS,
  DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES, DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS,
  DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_ENTRIES, DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS,
  DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_ENTRIES, DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS,
  DOCX_GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIME_ENTRIES, DOCX_GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIME_IDS,
  DOCX_GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIME_ENTRIES, DOCX_GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIME_IDS,
  DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_ENTRIES, DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS,
  DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_ENTRIES, DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS,
  DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_ENTRIES, DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_IDS,
  DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_ENTRIES, DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_IDS,
  DOCX_GH450_TABLE_GRID_SYNC_RUNTIME_ENTRIES, DOCX_GH450_TABLE_GRID_SYNC_RUNTIME_IDS,
  DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_ENTRIES, DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_IDS,
  DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_ENTRIES, DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_IDS,
  DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_ENTRIES, DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_IDS,
  DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_ENTRIES, DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_IDS,
  DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_ENTRIES, DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS,
  DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES, DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS,
  DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_ENTRIES, DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_IDS,
  DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_ENTRIES, DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_IDS,
  DOCX_GH453_C_BARGAP_WRITE_RUNTIME_ENTRIES, DOCX_GH453_C_BARGAP_WRITE_RUNTIME_IDS,
  DOCX_GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIME_ENTRIES, DOCX_GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIME_IDS,
  DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_ENTRIES, DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_IDS,
  DOCX_GH507_U19_CLEAR_RUNTIME_ENTRIES, DOCX_GH507_U19_CLEAR_RUNTIME_IDS,
  cacheKeyOf, HANDSHAKE_BODY, classifyHandshake } = require('../../core/runtime-identity.cjs');
const { BRIDGE_CAPABILITIES, BRIDGE_CLIENT_SRC, BRIDGE_WRITES, BRIDGE_WRITE_CLIENT_SRC, BRIDGE_NUMBERING_REMOVE_WRITE_CLIENT_SRC, BRIDGE_STYLE_NEXT_LINK_WRITE_CLIENT_SRC, BRIDGE_STYLE_NEXT_LINK_CLEAR_WRITE_CLIENT_SRC, BRIDGE_LIST_DETACH_WRITE_CLIENT_SRC, BRIDGE_HYPERLINK_REMOVE_WRITE_CLIENT_SRC, BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC, BRIDGE_GROUP_CHILD_IMAGE_RESIZE_WRITE_CLIENT_SRC, BRIDGE_GROUP_CHILD_IMAGE_REPLACE_WRITE_CLIENT_SRC, BRIDGE_HYPERLINK_REMOVE_TRACKED_WRITE_CLIENT_SRC, BRIDGE_HYPERLINK_ADD_TRACKED_WRITE_CLIENT_SRC, BRIDGE_NOTES_NUMBERING_WRITE_CLIENT_SRC, BRIDGE_IMAGE_ALTTITLE_WRITE_CLIENT_SRC, BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC, BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC, BRIDGE_CHART_SERIES_MARKER_WRITE_CLIENT_SRC, BRIDGE_LINE_ENDS_WRITE_CLIENT_SRC, BRIDGE_LINECHART_SHOWMARKER_WRITE_CLIENT_SRC, BRIDGE_TABLE_ROW_CANTSPLIT_WRITE_CLIENT_SRC, BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC, BRIDGE_PAGENUMBERING_WRITE_CLIENT_SRC, BRIDGE_CHART_AXISSCALE_WRITE_CLIENT_SRC, BRIDGE_CHART_BARGAP_WRITE_CLIENT_SRC, BRIDGE_TEXTBOX_AUTOFIT_WRITE_CLIENT_SRC, BRIDGE_CHART_DATA_WRITE_CLIENT_SRC } = require('./ds-bridge.cjs');
const { resolveConfigSource, sessionUserOf } = require('./config-source.cjs');
const { IMAGES_READ_CALL } = require('./docx-images-read.cjs');
const { SHAPES_READ_CALL } = require('./docx-shapes-read.cjs');
const { CHARTS_READ_CALL } = require('./docx-charts-read.cjs');
const { CONTENT_CONTROLS_READ_CALL } = require('./docx-content-controls-read.cjs');
const { REWRITE_NO_WRITE_REASONS } = require('../../adapters/docx/families/text.cjs');
const { CONTENT_CONTROL_VALUE_NO_WRITE_REASONS } = require('../../adapters/docx/families/content-control-value.cjs');
const { NO_WRITE_REASONS: TABLE_CELL_TEXT_FORMAT_NO_WRITE_REASONS } = require('../../adapters/docx/families/table-cell-text-format.cjs'); // GH #417 U4 round 2

// GH #359 (1) 1/2, generalized (core mutationCertainty, an owner-authorized core decision): each
// entry names ONE family/action's own command body as "a public reason vocabulary" (a simple
// string return) -- a scoped allowlist, never a blanket pass-through of every family's own
// `r.result` (most are not simple strings at all, e.g. table-row's own `{ok,stage}` object
// below). Adding a family here requires its own named, exported no-write-reasons list.
/**
 * GH #417 U4 round 8: what a command body RETURNED, lifted for the named-no-write check. A body returns either a reason string, or -- when it has a measured value to report -- { reason, detail }: `reason` is
 * what the family's list is asked about (an EXACT name), `detail` (a string, 300 chars max) travels beside it as the dispatch's `reasonDetail`. Nothing else is lifted; a list-less family lifts nothing.
 */
function liftNoWriteReason(noWriteReasons, result) {
  if (!noWriteReasons) return { reason: null, detail: null, listed: false };
  const isObj = !!result && typeof result === 'object' && typeof result.reason === 'string';
  const reason = typeof result === 'string' ? result : (isObj ? result.reason : null);
  const detail = isObj && typeof result.detail === 'string' && result.detail !== '' ? result.detail.slice(0, 300) : null;
  return { reason, detail, listed: reason !== null && noWriteReasons.includes(reason) };
}
const NO_WRITE_REASON_FAMILIES = new Map([
  ['text:rewrite', REWRITE_NO_WRITE_REASONS],
  ['contentControlValue:setContentControlValue', CONTENT_CONTROL_VALUE_NO_WRITE_REASONS],
  ['tableCellTextFormat:tableCellTextFormat', TABLE_CELL_TEXT_FORMAT_NO_WRITE_REASONS],
]);

/**
 * Euro-Office DOCX editor transport — the M1 driver contract on a real editor (M4).
 *
 *   open / close / forceSave / canSave / readLive / dispatch / readPackage
 *
 * This is TRANSPORT, not Word semantics and not lifecycle: M1 decides when each is called, and
 * the DOCX adapter decides what a command means. The transport behaviour mirrors the source
 * session module (joskapista44/euro-mcp f8c6d6cf docx-minimal-editor-session.cjs), which is the
 * measured reference for the editor runtime; it is re-expressed here, not copied.
 *
 * READS ARE READ-ONLY BY CONSTRUCTION. readLive returns the editor's HTML projection plus run
 * properties from PROPERTY_QUERY, a constant body that only calls Get* methods (static gate:
 * test/static/driver-read-query.test.cjs). No adapter code is ever executed as a read.
 *
 * Playwright is injected (`loadPlaywright`), so this module has no dependency the core suite needs.
 *
 * SAVE CONFIRMATION (M7, variant A -- owner GO 2026-10-03, owner channel): the XLSX driver's save sequence on the SAME
 * observer module (save-ack.cjs, reused as is; the DS word and cell SDKs speak the same save protocol, and the LIVE
 * probe measured it on this editor -- docs/evidence/M7-DOCX-SAVE-ACK-PROBE.md):
 *   open      the editor <-> DS socket of THIS session observed from its first frame (DS host + document key)
 *   dispatch  any write attempt marks the session mutated
 *   forceSave the last save acked FIRST, then ONE editor forceSave, then its OWN confirmation; a write-free session
 *             starts no forceSave
 *   close     the ack awaited BEFORE requestClose; the FINAL save-ack and confirmation evaluated AFTER requestClose and
 *             the teardown; a late send, a late anomaly or a failed close leaves no confirmation standing; a teardown
 *             failure is reported, never swallowed
 * A confirmation is the server's report of the save, not a check of the stored content.
 */

/**
 * M8 DOCX internal build gate (owner decision A, owner channel, 2026-10-05) -- NARROWED to the ONE
 * remaining internal WRITE dependency after the W-B1920-C1 bridge cutover (card
 * an internal branch; the owner, owner channel 9-10. pont: "Ha
 * B19/B20 PASS: a DOCX driver atallhat Bridge-re es a kozvetlen dependency eltavolithato. Ne legyen
 * production fallback BRIDGE -> DIRECT_INTERNAL ut."). The two internal READS this gate used to cover
 * (CNum.GetLvl(k).GetFormat, M5 gate 7; CTable.TableGridCalc, M5 gate 8) are GONE from this driver --
 * replaced by docx.numbering.levelFormat.read/v1 and docx.table.effectiveGrid.read/v1 through
 * propertyQuery()'s own BRIDGE_CLIENT_SRC call, with NO internal fallback: a bridge failure (any of
 * the five fail-closed gates, or the capability's own refusal) leaves the field unread (null), the
 * same "null = unread, never a default" contract this driver already honoured for them.
 *   CParagraph.RemoveNumPr()     WRITE -- CUT OVER (M11.5d.4) to the word /2 Bridge WRITE docx.paragraph.numbering.remove/v1
 *   CNum.GetLvl(k).GetFormat()   READ  -- CUT OVER to the Word bridge (BRIDGE_CAPABILITIES.DOCX_LIST_LEVEL_FORMAT_READ)
 *   CTable.TableGridCalc         READ  -- CUT OVER to the Word bridge (BRIDGE_CAPABILITIES.DOCX_TABLE_GRID_READ)
 */
/**
 * M11.5d.4 (owner: M11.5 continuous mandate, internal tracker): B18 runs ONLY through the word /2 Bridge WRITE
 * capability, so the numbering-removal command is narrowed to /2 -- the driver's second line behind the list family's own
 * refusal. No direct internal path and no fallback to one exists.
 */
const B18_BRIDGE_WRITE_RUNTIMES = DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS;
/**
 * M11.5e.4 (owner: M11.5 continuous mandate, internal tracker): B21 runs ONLY through the word /3 Bridge READ
 * capability docx.section.variantState.read/v1, so the section-variant-state read is narrowed to /3 -- the driver's
 * second line behind the header/footer family's own refusal. No direct internal path and no fallback to one exists.
 */
const B21_BRIDGE_READ_RUNTIMES = DOCX_B21_BRIDGE_READ_RUNTIME_IDS;
/** GH #292 S4: the next / linked style WRITE runs ONLY through the word /4 Bridge WRITE docx.style.nextLink.write/v1 -- the driver's
 * second line behind the style-definition family's own refusal. No direct internal path and no fallback to one exists. */
const S4_BRIDGE_WRITE_RUNTIMES = DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS;
/** GH #507 U19: the next / linked style CLEAR (null) runs ONLY through the word /19 Bridge WRITE docx.style.nextLink.clear/v1 --
 * the driver's second line behind the style-definition family's own refusal. No direct internal path (write/v1's own target
 * pre-check refuses a null/empty target before any read -- GH #507's own static finding) and no fallback to one exists. EMPTY on
 * every runtime below /19 by construction, not a measured absence: no Bridge candidate has been deployed anywhere with it yet --
 * the LIVE acceptance round on a disposable test instance is the gate, same warrant every prior first-introduction list above used. */
const S19_BRIDGE_WRITE_RUNTIMES = DOCX_GH507_U19_CLEAR_RUNTIME_IDS;
/** GH #293 L7: the list members READ and the list detach WRITE run ONLY through the word /5 Bridge (docx.numbering.listMembers.read/v1,
 * docx.numbering.listDetach.write/v1) -- the driver's second line behind the numbering family's own refusal. No direct internal path. */
const L7_BRIDGE_RUNTIMES = DOCX_GH293L7_BRIDGE_RUNTIME_IDS;
/** GH #378 U2b-2: remove_link runs ONLY through the word /6 Bridge WRITE docx.hyperlink.remove.write/v1 -- the driver's
 * second line behind the hyperlink-remove family's own refusal. No direct internal path (the U2b-1 LIVE probe measured
 * the engine's own RemoveHyperlink is unreachable from the public Api surface) and no fallback. */
const GH378_BRIDGE_RUNTIMES = DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS;
/** GH #486 U2b: the note-safe removal branch (a note-reference-containing target is unwrapped
 * with ClearNotesOnPreDelete disabled around the splice, instead of being refused) exists ONLY on
 * the runtimes in this narrower sub-list -- the adapter's classify() uses this to decide whether
 * to pre-filter a note-ref target (older runtimes keep the PRE-U2b refusal). */
const GH486_U2B_NOTE_SAFE_REMOVE_RUNTIMES = DOCX_GH486_U2B_NOTE_SAFE_REMOVE_RUNTIME_IDS;
/** GH #486 U2a review fix: the field-removal branch (a HYPERLINK-type field is
 * resolved and removed, not merely detected) exists ONLY on the runtimes in this narrower
 * sub-list -- the adapter's own candidate pool uses this to decide whether to include a field at
 * all; on every other runtime the pool stays ordinary-hyperlink-only, byte-identical to the
 * pre-U2a behaviour that already shipped there. */
const GH486_U2A_FIELD_REMOVE_RUNTIMES = DOCX_GH486_U2A_FIELD_REMOVE_RUNTIME_IDS;
/** GH #428 B3: the document's own write-protection state read (docx.document.protection.read/v1) runs ONLY through the
 * word /7 Bridge READ -- the driver's second line behind the adapter-level protection gate's own refusal. No direct
 * internal path (the object's getters/fields have no public ApiDocument wrapper) and no fallback to one exists. */
const DOCUMENT_PROTECTION_BRIDGE_RUNTIMES = DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS;
/** GH #470 (Track Changes 3/10): accept_change runs ONLY through a word Bridge WRITE
 * docx.revision.accept.one/v1 -- the driver's second line behind the family's own refusal. No
 * direct internal path (CDocument.prototype.AcceptRevisionChange is reachable only through
 * ApiDocument.Document, NOT the public Builder surface -- GH #394 U1's own LIVE finding) and no
 * fallback. The runtime list this reads is EMPTY today (runtime-identity.cjs's own comment): no
 * Bridge candidate has been built or deployed for this capability yet, so this flag is `false` on
 * every runtime by construction, not a measured absence. */
const GH470_BRIDGE_WRITE_RUNTIMES = DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS;
/** GH #485 U3 Unit C: the group-shape child image RESIZE write (docx.groupChild.image.resize.write/v1)
 * exists ONLY on the runtimes in this list -- the family's own classify()/resolve() uses this to decide
 * whether a selector.groupChildIndex target is reachable at all. */
const GH485_U3_GROUP_CHILD_IMAGE_RESIZE_RUNTIMES = DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS;
/** GH #485 U3 Unit C follow-up: the group-shape child image REPLACE write
 * (docx.groupChild.image.replace.write/v1), the SAME shape as the resize list above. */
const GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIMES = DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS;
/** GH #479 U11.2c-B: the tracked hyperlink removal write (docx.hyperlink.remove.tracked.write/v1) exists ONLY on the runtimes in this list (word /10). */
const GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIMES = DOCX_GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIME_IDS;
/** GH #479 U11.2c-A: the tracked hyperlink ADD write (docx.hyperlink.add.tracked.write/v1) exists ONLY on the runtimes in this list (word /10). */
const GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIMES = DOCX_GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIME_IDS;
/** GH #481 U2: the footnote/endnote numbering write (docx.notes.numbering.write/v1) exists ONLY on the runtimes in this list -- EMPTY today (no Bridge candidate built/deployed for it yet). */
const GH481_U2_NOTES_NUMBERING_WRITE_RUNTIMES = DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS;
/** GH #481 U2b: the companion footnote/endnote numbering read (docx.notes.numbering.read/v1) exists ONLY on the runtimes in this list -- EMPTY today, same reason. */
const GH481_U2B_NOTES_NUMBERING_READ_RUNTIMES = DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS;
/** GH #488 U2: the image docPr alt/title write (docx.image.docPr.altTitle.write/v1) exists ONLY on the runtimes in this list -- EMPTY today (the Bridge candidate is built/offline-tested, GH488 U1b, but this family's own product-side dispatch has no LIVE round yet). */
const GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIMES = DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_IDS;
const GH450_TABLE_EXACT_HEIGHT_RUNTIMES = DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_IDS;
/** GH #450 U2 (b): the table grid-sync write (docx.table.grid.sync.write/v1) exists ONLY on the
 * runtimes in this list -- word /11 only, the SAME "introduced-at-this-runtime-only" shape the
 * exact-height list above uses. Unlike the exact-height gate, table-dimensions.cjs's own
 * dimensionsState() does NOT refuse a columnWidths request when this list does not cover the
 * runtime -- it just does not require the grid to match either (a best-effort upgrade). */
const GH450_TABLE_GRID_SYNC_RUNTIMES = DOCX_GH450_TABLE_GRID_SYNC_RUNTIME_IDS;
/** GH #453 U2: the chart series marker SYMBOL+SIZE write (docx.chart.series.marker.write/v1)
 * exists ONLY on the runtimes in this list -- word /11 only. UNLIKE the grid-sync gate above,
 * chart-format.cjs's own classify() DOES refuse a symbol/size marker request when this list does
 * not cover the runtime (the SAME hard gate the exact-height list uses): the public API has no
 * setter for either field at all, so there is no existing working behaviour to fall back to. */
const GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIMES = DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_IDS;
/** GH #443 U2: the shape line headEnd/tailEnd write (docx.shape.lineEnds.write/v1) exists ONLY on
 * the runtimes in this list -- word /12 only, the SAME hard gate the GH #450/#453 lists above use
 * (the public API has no arrowhead setter at all, so set_shape_line's classify() DOES refuse a
 * headEnd/tailEnd request when this list does not cover the runtime, never falling back). */
const GH443_U2_LINE_ENDS_WRITE_RUNTIMES = DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_IDS;
/** GH #453 "B": the line chart group marker switch write (docx.chart.lineChart.showMarker.write/v1)
 * exists ONLY on the runtimes in this list -- word /13 only, the SAME hard gate the GH #443 list
 * above uses (the engine has no setter for this group-level switch either, so
 * chart-format.cjs's own classify() DOES refuse a markers.show request when this list does not
 * cover the runtime, never falling back). */
const GH453_B_LINE_GROUPMARKER_WRITE_RUNTIMES = DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_IDS;
/** GH #466 U1-G8: the table row cantSplit write (docx.table.row.cantSplit.write/v1) exists ONLY on the runtimes in this list -- word /13 only, the SAME hard gate the GH #453 "B" list above uses (the public
 * row object has no setter that reaches the stored w:trPr, so set_table_dimensions' own classify() DOES refuse a rowFlags request when this list does not cover the runtime, never falling back). */
const GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIMES = DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_IDS;
/** GH #466 U1-G12: the section columns clearStale write (docx.section.columns.clearStale.write/v1) exists ONLY on the runtimes in this list -- word /13 only. Unlike the hard-gated writes above, set_page_setup's equal-columns branch is NOT refused below /13:
 * the family's own resolve() sets the Bridge flag only when this list covers the runtime, so a /11-/12 equal-columns request stays byte-identical to before this unit (the measured stale-children warning stays). */
const GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIMES = DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS;
/** GH #424 WRITE: the section page-numbering write (docx.section.pageNumbering.write/v1) exists ONLY on the runtimes in this list -- word /14 only, the SAME hard gate the GH #453 "B"/GH #466 lists above use
 * (the public ApiSection surface has no setter for either field, so set_page_setup's own classify() DOES refuse a format/continueFromPrevious request when this list does not cover the runtime, never falling back). */
const GH424_PAGENUMBERING_WRITE_RUNTIMES = DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS;
/** GH #422 U7: the paragraph field-spans READ (docx.paragraph.fieldSpans.read/v1) exists ONLY on the runtimes in this list -- word /15 only, the SAME hard gate every Bridge-only capability above uses; text.cjs's classify() refuses a placeholder rewrite of a field paragraph on any other runtime, named, before dispatch. */
const GH422_U7_FIELDSPANS_READ_RUNTIMES = DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_IDS;
/** GH #453 C U2: the chart value-axis scale write (docx.chart.axisScale.write/v1) and the clustered-column gap/overlap write (docx.chart.barGap.write/v1) exist ONLY on the runtimes in these lists -- word /16 only, the SAME hard gate every Bridge-only
 * capability above uses (the public chart API has no setter for either; chart-format.cjs's own classify() DOES refuse an axes.val.<scale> / bar request when the list does not cover the runtime, never falling back). */
const GH453_C_AXISSCALE_WRITE_RUNTIMES = DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_IDS;
const GH453_C_BARGAP_WRITE_RUNTIMES = DOCX_GH453_C_BARGAP_WRITE_RUNTIME_IDS;
/** GH #441 U-AF2: the text box autofit write (docx.shape.textbox.autofit.
 * write/v1) exists ONLY on the runtimes in this list -- word /17 only, the SAME hard gate the
 * GH #450/#453/#443 lists above use (set_textbox_layout's public SetPaddings/
 * SetVerticalTextAlign have no autofit setter at all, so its classify() DOES refuse an autofit
 * request when this list does not cover the runtime, never falling back). */
const GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIMES = DOCX_GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIME_IDS;
/** GH #453 D U2: the chart data write (docx.chart.data.write/v1) exists ONLY on the runtimes in this list -- word /18 only, the SAME hard gate every Bridge-only capability above uses (the public ApiChart setters write the cache only; set_chart_data's classify() DOES refuse when the list does not cover the runtime, never falling back). */
const GH453_D_CHARTDATA_WRITE_RUNTIMES = DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_IDS;
/** The dependency name a command's meta.internal carries -> its build list. Empty since M11.5e.4 (B21 left it); kept for
 * any future named internal dependency and exercised by its own generic test. */
const DOCX_INTERNAL_WRITE_RUNTIMES = Object.freeze({});

/** The runtime gate of THIS session: its DS runtime identity, whether the B18 Bridge WRITE is proven on it, and whether the B21 Bridge READ is proven on it. */
function internalGateOf(runtime) {
  return Object.freeze({ runtime: runtime || null, numberingRemoveBridge: !!runtime && B18_BRIDGE_WRITE_RUNTIMES.includes(runtime),
    sectionVariant: !!runtime && B21_BRIDGE_READ_RUNTIMES.includes(runtime), styleNextLinkBridge: !!runtime && S4_BRIDGE_WRITE_RUNTIMES.includes(runtime),
    listScopeBridge: !!runtime && L7_BRIDGE_RUNTIMES.includes(runtime), hyperlinkRemoveBridge: !!runtime && GH378_BRIDGE_RUNTIMES.includes(runtime),
    hyperlinkRemoveNoteSafeBridge: !!runtime && GH486_U2B_NOTE_SAFE_REMOVE_RUNTIMES.includes(runtime),
    hyperlinkRemoveFieldBridge: !!runtime && GH486_U2A_FIELD_REMOVE_RUNTIMES.includes(runtime),
    documentProtectionBridge: !!runtime && DOCUMENT_PROTECTION_BRIDGE_RUNTIMES.includes(runtime),
    revisionAcceptBridge: !!runtime && GH470_BRIDGE_WRITE_RUNTIMES.includes(runtime),
    groupChildImageResizeBridge: !!runtime && GH485_U3_GROUP_CHILD_IMAGE_RESIZE_RUNTIMES.includes(runtime),
    groupChildImageReplaceBridge: !!runtime && GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIMES.includes(runtime),
    hyperlinkRemoveTrackedBridge: !!runtime && GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIMES.includes(runtime),
    hyperlinkAddTrackedBridge: !!runtime && GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIMES.includes(runtime),
    notesNumberingWriteBridge: !!runtime && GH481_U2_NOTES_NUMBERING_WRITE_RUNTIMES.includes(runtime),
    notesNumberingReadBridge: !!runtime && GH481_U2B_NOTES_NUMBERING_READ_RUNTIMES.includes(runtime),
    imageAltTitleWriteBridge: !!runtime && GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIMES.includes(runtime),
    tableExactHeightWriteBridge: !!runtime && GH450_TABLE_EXACT_HEIGHT_RUNTIMES.includes(runtime),
    tableGridSyncBridge: !!runtime && GH450_TABLE_GRID_SYNC_RUNTIMES.includes(runtime),
    chartSeriesMarkerSymbolSizeWriteBridge: !!runtime && GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIMES.includes(runtime),
    lineEndsWriteBridge: !!runtime && GH443_U2_LINE_ENDS_WRITE_RUNTIMES.includes(runtime),
    lineChartShowMarkerWriteBridge: !!runtime && GH453_B_LINE_GROUPMARKER_WRITE_RUNTIMES.includes(runtime),
    tableRowCantSplitWriteBridge: !!runtime && GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIMES.includes(runtime),
    sectionColumnsClearStaleWriteBridge: !!runtime && GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIMES.includes(runtime),
    pageNumberingWriteBridge: !!runtime && GH424_PAGENUMBERING_WRITE_RUNTIMES.includes(runtime),
    fieldSpansReadBridge: !!runtime && GH422_U7_FIELDSPANS_READ_RUNTIMES.includes(runtime),
    chartAxisScaleWriteBridge: !!runtime && GH453_C_AXISSCALE_WRITE_RUNTIMES.includes(runtime),
    chartBarGapWriteBridge: !!runtime && GH453_C_BARGAP_WRITE_RUNTIMES.includes(runtime),
    textboxAutofitWriteBridge: !!runtime && GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIMES.includes(runtime),
    chartDataWriteBridge: !!runtime && GH453_D_CHARTDATA_WRITE_RUNTIMES.includes(runtime),
    styleNextLinkClearBridge: !!runtime && S19_BRIDGE_WRITE_RUNTIMES.includes(runtime) });
}

/**
 * M11.5d.4: the in-editor B18 client, prepended ONLY to a numbering-removal command (every other command stays
 * byte-identical):
 *   __eoB18Remove(text, level)   the Bridge WRITE gate on the word /2 entry, then ONE docx.paragraph.numbering.remove/v1
 *                                write() through __eoBridgeNumberingRemove (ds-bridge.cjs: the receipt rule; a refusal
 *                                after the removal call is uncertain, mutation UNKNOWN). Never retried; the core re-reads.
 */
function b18BridgeWritePrelude() {
  const W = BRIDGE_WRITES.PARAGRAPH_NUMBERING_REMOVE_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_NUMBERING_REMOVE_WRITE_CLIENT_SRC}
  const __eoB18Remove = (text, level) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_B18_BRIDGE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeNumberingRemove(g.bridge, ${JSON.stringify(W.id)}, { text, level });
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #292 S4: the in-editor next / link client, prepended ONLY to a modify_style command that sets one:
 *   __eoS4Gate()               the Bridge WRITE gate on the word /4 entry (the body calls it BEFORE any public setter)
 *   __eoS4Write(bridge, args)  ONE docx.style.nextLink.write/v1 write() through __eoBridgeStyleNextLink (ds-bridge.cjs: the receipt
 *                              rule). Never retried; the core re-reads.
 */
function s4BridgeWritePrelude() {
  const W = BRIDGE_WRITES.STYLE_NEXT_LINK_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_STYLE_NEXT_LINK_WRITE_CLIENT_SRC}
  const __eoS4Gate = () => __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_ENTRIES)});
  const __eoS4Write = (bridge, args) => __eoBridgeStyleNextLink(bridge, ${JSON.stringify(W.id)}, args);
`;
}
/**
 * GH #507 U19: the in-editor next / link CLEAR client, prepended ONLY to a modify_style command that clears one (every other
 * command stays byte-identical):
 *   __eoS19Gate()               the Bridge WRITE gate on the word /19 entry (the body calls it BEFORE any public setter)
 *   __eoS19Clear(bridge, args)  ONE docx.style.nextLink.clear/v1 write() through __eoBridgeStyleNextLinkClear (ds-bridge.cjs:
 *                               the receipt rule). Never retried; the core re-reads.
 * Self-contained (its own copy of BRIDGE_CLIENT_SRC/BRIDGE_WRITE_CLIENT_SRC) -- used ONLY when a command needs the clear
 * capability and NOT the plain write/v1 one; s4AndS19BridgeWritePrelude() below is the mixed-field case (never both copies of
 * the shared boilerplate in the same script: a `const` redeclaration would throw).
 */
function s19BridgeWritePrelude() {
  const W = BRIDGE_WRITES.STYLE_NEXT_LINK_CLEAR_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_STYLE_NEXT_LINK_CLEAR_WRITE_CLIENT_SRC}
  const __eoS19Gate = () => __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH507_U19_CLEAR_RUNTIME_ENTRIES)});
  const __eoS19Clear = (bridge, args) => __eoBridgeStyleNextLinkClear(bridge, ${JSON.stringify(W.id)}, args);
`;
}
/**
 * GH #507 U19: the MIXED case -- one modify_style command that SETS one field (next/link) while CLEARING the other in the
 * same call. Includes the shared boilerplate exactly once, then both capability-specific client sections (no duplicate
 * `const` declarations).
 */
function s4AndS19BridgeWritePrelude() {
  const W4 = BRIDGE_WRITES.STYLE_NEXT_LINK_WRITE, W19 = BRIDGE_WRITES.STYLE_NEXT_LINK_CLEAR_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_STYLE_NEXT_LINK_WRITE_CLIENT_SRC}${BRIDGE_STYLE_NEXT_LINK_CLEAR_WRITE_CLIENT_SRC}
  const __eoS4Gate = () => __eoBridgeWriteGate(${JSON.stringify(W4.id)}, ${W4.version}, ${JSON.stringify(DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_ENTRIES)});
  const __eoS4Write = (bridge, args) => __eoBridgeStyleNextLink(bridge, ${JSON.stringify(W4.id)}, args);
  const __eoS19Gate = () => __eoBridgeWriteGate(${JSON.stringify(W19.id)}, ${W19.version}, ${JSON.stringify(DOCX_GH507_U19_CLEAR_RUNTIME_ENTRIES)});
  const __eoS19Clear = (bridge, args) => __eoBridgeStyleNextLinkClear(bridge, ${JSON.stringify(W19.id)}, args);
`;
}
/**
 * GH #293 L7: the in-editor list detach client, prepended ONLY to a set_numbering scope 'list' command whose list shares its definition
 * (every other command stays byte-identical):
 *   __eoL7Gate()              the Bridge WRITE gate on the word /5 entry (a gate refusal writes nothing)
 *   __eoL7Detach(bridge, args) ONE docx.numbering.listDetach.write/v1 write() through __eoBridgeListDetach (ds-bridge.cjs: the receipt rule)
 */
function l7BridgeWritePrelude() {
  const W = BRIDGE_WRITES.LIST_DETACH_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_LIST_DETACH_WRITE_CLIENT_SRC}
  const __eoL7Gate = () => __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH293L7_BRIDGE_RUNTIME_ENTRIES)});
  const __eoL7Detach = (bridge, args) => __eoBridgeListDetach(bridge, ${JSON.stringify(W.id)}, args);
`;
}
/**
 * GH #378 U2b-2: the in-editor hyperlink-remove client, prepended ONLY to a remove_link command (every other
 * command stays byte-identical):
 *   __eoGh378Remove(text, matchText)   the Bridge WRITE gate on the word /6 entry, then ONE
 *                                      docx.hyperlink.remove.write/v1 write() through __eoBridgeHyperlinkRemove
 *                                      (ds-bridge.cjs: the receipt rule). The handler resolves BOTH the
 *                                      paragraph and the hyperlink itself -- no local lookup needed here,
 *                                      the SAME shape __eoB18Remove(text, level) above uses. Never retried;
 *                                      the core re-reads.
 */
function gh378BridgeWritePrelude() {
  const W = BRIDGE_WRITES.HYPERLINK_REMOVE_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_HYPERLINK_REMOVE_WRITE_CLIENT_SRC}
  const __eoGh378Remove = (text, matchText) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH378_BRIDGE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeHyperlinkRemove(g.bridge, ${JSON.stringify(W.id)}, matchText === undefined ? { text } : { text, matchText });
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #470 (Track Changes 3/10): the in-editor revision-
 * single-write client, prepended ONLY to an accept_change/reject_change command (every other
 * command stays byte-identical):
 *   __eoGh470RevisionWrite(fields)   the Bridge WRITE gate on the word /8 entry, then ONE
 *                                    docx.revision.single.write/v1 write() through
 *                                    __eoBridgeRevisionSingleWrite (ds-bridge.cjs: the receipt
 *                                    rule). The handler resolves the target itself from the fields
 *                                    sent -- no local lookup needed here, the SAME shape
 *                                    __eoGh378Remove(text, matchText) above uses. Never retried;
 *                                    the core re-reads.
 */
function gh470BridgeWritePrelude() {
  const W = BRIDGE_WRITES.REVISION_SINGLE_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC}
  const __eoGh470RevisionWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeRevisionSingleWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #485 U3 Unit C: the in-editor group-shape child image RESIZE client, prepended ONLY to a
 * set_image_size command whose target carries a groupChildIndex (every other command stays
 * byte-identical):
 *   __eoGh485U3ResizeWrite(fields)   the Bridge WRITE gate on the word /10 entry, then ONE
 *                                    docx.groupChild.image.resize.write/v1 write() through
 *                                    __eoBridgeGroupChildImageResize (ds-bridge.cjs: the receipt
 *                                    rule). The handler resolves the target itself from the fields
 *                                    sent (text/ordinal/groupChildIndex) -- no local lookup needed
 *                                    here, the SAME shape __eoGh470RevisionWrite(fields) above
 *                                    uses. Never retried; the core re-reads.
 */
function gh485U3ResizeBridgeWritePrelude() {
  const W = BRIDGE_WRITES.GROUP_CHILD_IMAGE_RESIZE_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_GROUP_CHILD_IMAGE_RESIZE_WRITE_CLIENT_SRC}
  const __eoGh485U3ResizeWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeGroupChildImageResize(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #485 U3 Unit C follow-up: the in-editor group-shape child image REPLACE client, prepended
 * ONLY to a replace_image command whose target carries a groupChildIndex (every other command
 * stays byte-identical) -- the SAME shape gh485U3ResizeBridgeWritePrelude above uses.
 *   __eoGh485U3ReplaceWrite(fields)   the Bridge WRITE gate on the word /10 entry, then ONE
 *                                     docx.groupChild.image.replace.write/v1 write() through
 *                                     __eoBridgeGroupChildImageReplace (ds-bridge.cjs: the receipt
 *                                     rule). The handler resolves the target AND produces the new
 *                                     raster id itself from the fields sent (text/ordinal/
 *                                     groupChildIndex/source) -- no local lookup needed here.
 *                                     Never retried; the core re-reads.
 */
/**
 * GH #479 U11.2c-B: the in-editor tracked hyperlink removal client, prepended ONLY to a remove_link command under track mode ON (every other command stays byte-identical).
 *   __eoGh479U112cbRemoveTracked(fields)   the Bridge WRITE gate on the word /10 entry, then ONE docx.hyperlink.remove.tracked.write/v1 write() through __eoBridgeHyperlinkRemoveTracked
 *                                          (ds-bridge.cjs: the receipt rule). The handler resolves the paragraph AND the link itself from { text, matchText } -- no local lookup. Never retried.
 */
function gh479U112cbRemoveTrackedPrelude() {
  const W = BRIDGE_WRITES.HYPERLINK_REMOVE_TRACKED_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_HYPERLINK_REMOVE_TRACKED_WRITE_CLIENT_SRC}
  const __eoGh479U112cbRemoveTracked = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeHyperlinkRemoveTracked(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #479 U11.2c-A: the in-editor tracked hyperlink ADD client, prepended ONLY to an add_link command under track mode ON (every other command stays byte-identical).
 *   __eoGh479U112caAddTracked(fields)   the Bridge WRITE gate on the word /10 entry, then ONE docx.hyperlink.add.tracked.write/v1 write() through __eoBridgeHyperlinkAddTracked. Never retried.
 */
function gh479U112caAddTrackedPrelude() {
  const W = BRIDGE_WRITES.HYPERLINK_ADD_TRACKED_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_HYPERLINK_ADD_TRACKED_WRITE_CLIENT_SRC}
  const __eoGh479U112caAddTracked = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeHyperlinkAddTracked(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #481 U2: the in-editor footnote/endnote numbering write client, prepended ONLY to a
 * set_note_numbering command (every other command stays byte-identical).
 *   __eoGh481NotesNumberingWrite(fields)   the Bridge WRITE gate on the word /10 entry, then ONE docx.notes.numbering.write/v1 write() through __eoBridgeNotesNumberingWrite. Never retried.
 */
function gh481NotesNumberingWritePrelude() {
  const W = BRIDGE_WRITES.NOTES_NUMBERING_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_NOTES_NUMBERING_WRITE_CLIENT_SRC}
  const __eoGh481NotesNumberingWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeNotesNumberingWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #488 U2: the in-editor image docPr alt/title write client, prepended ONLY to a
 * set_image_alt_text command (every other command stays byte-identical).
 *   __eoGh488ImageAltTitleWrite(fields)   the Bridge WRITE gate on the word /11 entry, then ONE docx.image.docPr.altTitle.write/v1 write() through __eoBridgeImageAltTitleWrite. Never retried.
 */
function gh488U2ImageAltTitleWritePrelude() {
  const W = BRIDGE_WRITES.IMAGE_ALTTITLE_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_IMAGE_ALTTITLE_WRITE_CLIENT_SRC}
  const __eoGh488ImageAltTitleWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeImageAltTitleWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #450 U4 (a LIVE finding on prod /11: a set_table_dimensions step combining an
 * exact rowHeights entry WITH columnWidths dispatched into DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH
 * / DISPATCHED_OUTCOME_UNKNOWN, cleanup FAILED): gh450TableExactHeightWritePrelude() and
 * gh450TableGridSyncWritePrelude() (and gh453ChartSeriesMarkerWritePrelude()) each used to embed
 * their OWN copy of BRIDGE_CLIENT_SRC + BRIDGE_WRITE_CLIENT_SRC. table-dimensions.cjs's lower()
 * can set BOTH meta.bridgeTableExactHeightWrite AND meta.bridgeTableGridSyncWrite on the SAME
 * command (a 'exact' rowHeights entry together with columnWidths, on a runtime where BOTH word
 * /11 Bridge capabilities are proven) -- the call site below then concatenated BOTH preludes, and
 * the combined script carried `const __eoBridgeWriteGate = ...` (and `__eoBridgeRead`, `__eoBridgeWrite`)
 * TWICE. `new Function(src)` (docx-driver.cjs's own runInEditor) throws a SyntaxError
 * ("Identifier '__eoBridgeRead' has already been declared" -- V8 reports whichever duplicate
 * identifier its parser reaches first, here BRIDGE_CLIENT_SRC's own `__eoBridgeRead`, ahead of
 * BRIDGE_WRITE_CLIENT_SRC's `__eoBridgeWriteGate`/`__eoBridgeWrite`; either block duplicated
 * alone would throw the same way) on that duplicate `const`
 * BEFORE any editor callback runs; runInEditor's own try/catch turns that into a clean
 * `{ ok:false, outcome:'call-threw', error: '...already been declared' }` -- which is exactly
 * `dispatchResult.ok !== true` with `generationAfter > generationBefore` already true (the
 * session bumps the mutation generation before calling the driver at all, per
 * core/execution/uncertainty.cjs's own header), i.e. classifyDispatchAttempt's
 * DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH branch -- not a clean, no-mutation refusal.
 *
 * NEITHER of these three capability clients ever calls __eoBridgeRead (confirmed by reading
 * BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC / BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC /
 * BRIDGE_CHART_SERIES_MARKER_WRITE_CLIENT_SRC: each calls the bridge's own write entry directly), so
 * BRIDGE_CLIENT_SRC was always dead weight here. The fix: these three functions no longer embed
 * EITHER shared base block themselves -- they are "client-only" (the capability-specific source +
 * the thin wrapper function), and the call site below prepends BRIDGE_WRITE_CLIENT_SRC EXACTLY
 * ONCE, ahead of whichever of the three client blocks a command actually needs (never duplicated,
 * even when two or three combine on one command). `b21BridgeReadPrelude()` is UNCHANGED and still
 * fully self-contained: it IS called standalone, in isolation, by
 * test/acceptance/docx-b21-bridge-read-cutover.test.cjs, and it never currently combines with
 * these three on the same command (a different family/intent), so there is no live collision to
 * fix there -- narrowing the fix to the three functions that actually caused the uncertain receipt
 * keeps this change surgical.
 */
function gh450TableExactHeightWriteClientOnly() {
  const W = BRIDGE_WRITES.TABLE_EXACT_HEIGHT_WRITE;
  return `${BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC}
  const __eoGh450TableExactHeightWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeTableExactHeightWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #450 U2 (b) / U4: the in-editor table grid-sync write client -- CLIENT-ONLY, see
 * gh450TableExactHeightWriteClientOnly()'s own header for why the shared base block moved to the
 * call site.
 *   __eoGh450TableGridSyncWrite(fields)   the Bridge WRITE gate on the word /11 entry, then ONE docx.table.grid.sync.write/v1 write() through __eoBridgeTableGridSyncWrite. Never retried.
 */
function gh450TableGridSyncWriteClientOnly() {
  const W = BRIDGE_WRITES.GRID_SYNC_WRITE;
  return `${BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC}
  const __eoGh450TableGridSyncWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH450_TABLE_GRID_SYNC_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeTableGridSyncWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #453 U2 / GH #450 U4: the in-editor chart series marker SYMBOL+SIZE write client --
 * CLIENT-ONLY, see gh450TableExactHeightWriteClientOnly()'s own header. format_chart never
 * combines this with the two table-dimensions flags above (different family/intent), so this
 * capability was never part of that collision -- it moves to the same shape only so a
 * FUTURE combination (e.g. a task batching a table-dimensions step with a format_chart step) stays
 * safe by construction, not by re-discovering the same bug.
 *   __eoGh453ChartSeriesMarkerWrite(fields)   the Bridge WRITE gate on the word /11 entry, then ONE docx.chart.series.marker.write/v1 write() through __eoBridgeChartSeriesMarkerWrite. Never retried.
 */
function gh453ChartSeriesMarkerWriteClientOnly() {
  const W = BRIDGE_WRITES.CHART_SERIES_MARKER_WRITE;
  return `${BRIDGE_CHART_SERIES_MARKER_WRITE_CLIENT_SRC}
  const __eoGh453ChartSeriesMarkerWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeChartSeriesMarkerWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #443 U2: the in-editor shape line headEnd/tailEnd write client -- CLIENT-ONLY, see
 * gh450TableExactHeightWriteClientOnly()'s own header for why this shape (the shared base block
 * moves to the call site, never embedded here) matters: shape-edit.cjs's set_shape_line is a
 * single-intent command (never combined with table-dimensions/format_chart in one callCommand),
 * so this was never part of that duplicate-const collision -- it uses the SAME shape only so a
 * FUTURE combination stays safe by construction.
 *   __eoGh443U2LineEndsWrite(fields)   the Bridge WRITE gate on the word /12 entry, then ONE docx.shape.lineEnds.write/v1 write() through __eoBridgeLineEndsWrite. Never retried.
 */
function gh443U2LineEndsWriteClientOnly() {
  const W = BRIDGE_WRITES.LINE_ENDS_WRITE;
  return `${BRIDGE_LINE_ENDS_WRITE_CLIENT_SRC}
  const __eoGh443U2LineEndsWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeLineEndsWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #453 "B": the in-editor line chart group marker switch write client -- CLIENT-ONLY, the SAME
 * shape gh443U2LineEndsWriteClientOnly() above uses (chart-format.cjs's format_chart is a
 * single-intent command never combined with another family in one callCommand, so this was never
 * part of the duplicate-const collision gh450TableExactHeightWriteClientOnly()'s own header
 * describes).
 *   __eoGh453BLineChartShowMarkerWrite(fields)   the Bridge WRITE gate on the word /13 entry, then ONE docx.chart.lineChart.showMarker.write/v1 write() through __eoBridgeLineChartShowMarkerWrite. Never retried.
 */
function gh453BLineChartShowMarkerWriteClientOnly() {
  const W = BRIDGE_WRITES.LINECHART_SHOWMARKER_WRITE;
  return `${BRIDGE_LINECHART_SHOWMARKER_WRITE_CLIENT_SRC}
  const __eoGh453BLineChartShowMarkerWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeLineChartShowMarkerWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #453 C U2: the in-editor chart value-axis scale write client -- CLIENT-ONLY, the SAME shape gh453BLineChartShowMarkerWriteClientOnly() above uses.
 *   __eoGh453CChartAxisScaleWrite(fields)   the Bridge WRITE gate on the word /16 entry, then ONE docx.chart.axisScale.write/v1 write() through __eoBridgeChartAxisScaleWrite. Never retried.
 */
function gh453CChartAxisScaleWriteClientOnly() {
  const W = BRIDGE_WRITES.CHART_AXISSCALE_WRITE;
  return `${BRIDGE_CHART_AXISSCALE_WRITE_CLIENT_SRC}
  const __eoGh453CChartAxisScaleWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeChartAxisScaleWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #453 C U2: the in-editor clustered-column gapWidth / overlap write client -- CLIENT-ONLY, the SAME shape as the axis-scale client above.
 *   __eoGh453CChartBarGapWrite(fields)   the Bridge WRITE gate on the word /16 entry, then ONE docx.chart.barGap.write/v1 write() through __eoBridgeChartBarGapWrite. Never retried.
 */
function gh453CChartBarGapWriteClientOnly() {
  const W = BRIDGE_WRITES.CHART_BARGAP_WRITE;
  return `${BRIDGE_CHART_BARGAP_WRITE_CLIENT_SRC}
  const __eoGh453CChartBarGapWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH453_C_BARGAP_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeChartBarGapWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #453 D U2: the in-editor chart data write client -- CLIENT-ONLY, the SAME shape gh453CChartAxisScaleWriteClientOnly() above uses.
 *   __eoGh453DChartDataWrite(fields)   the Bridge WRITE gate on the word /18 entry, then ONE docx.chart.data.write/v1 write() through __eoBridgeChartDataWrite. Never retried.
 */
function gh453DChartDataWriteClientOnly() {
  const W = BRIDGE_WRITES.CHART_DATA_WRITE;
  return `${BRIDGE_CHART_DATA_WRITE_CLIENT_SRC}
  const __eoGh453DChartDataWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeChartDataWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #466 U1-G8: the in-editor table row cantSplit write client -- CLIENT-ONLY, the SAME shape gh450TableExactHeightWriteClientOnly() above uses (set_table_dimensions' single command body calls it per row flag, after its
 * own preconditions held).
 *   __eoGh466TableRowCantSplitWrite(fields)   the Bridge WRITE gate on the word /13 entry, then ONE docx.table.row.cantSplit.write/v1 write() through __eoBridgeTableRowCantSplitWrite. Never retried.
 */
function gh466TableRowCantSplitWriteClientOnly() {
  const W = BRIDGE_WRITES.TABLE_ROW_CANTSPLIT_WRITE;
  return `${BRIDGE_TABLE_ROW_CANTSPLIT_WRITE_CLIENT_SRC}
  const __eoGh466TableRowCantSplitWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeTableRowCantSplitWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #466 U1-G12: the in-editor section columns clearStale write client -- CLIENT-ONLY, the SAME shape gh466TableRowCantSplitWriteClientOnly() above uses (set_page_setup's single command body calls it after SetEqualColumns, only when
 * the family's resolve() proved the /13 runtime).
 *   __eoGh466SectionColumnsClearStaleWrite(fields)   the Bridge WRITE gate on the word /13 entry, then ONE docx.section.columns.clearStale.write/v1 write() through __eoBridgeSectionColumnsClearStaleWrite. Never retried.
 */
function gh466SectionColumnsClearStaleWriteClientOnly() {
  const W = BRIDGE_WRITES.SECTION_COLUMNS_CLEARSTALE_WRITE;
  return `${BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC}
  const __eoGh466SectionColumnsClearStaleWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeSectionColumnsClearStaleWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true, alreadyClear: w.alreadyClear === true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #424 WRITE: the in-editor section page-numbering write client -- CLIENT-ONLY, the SAME shape
 * gh466SectionColumnsClearStaleWriteClientOnly() above uses (set_page_setup's single command body
 * calls it, only when the family's resolve() proved the /14 runtime).
 *   __eoGh424PageNumberingWrite(fields)   the Bridge WRITE gate on the word /14 entry, then ONE
 *   docx.section.pageNumbering.write/v1 write() through __eoBridgePageNumberingWrite. Never retried.
 */
function gh424PageNumberingWriteClientOnly() {
  const W = BRIDGE_WRITES.PAGENUMBERING_WRITE;
  return `${BRIDGE_PAGENUMBERING_WRITE_CLIENT_SRC}
  const __eoGh424PageNumberingWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgePageNumberingWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true, applied: w.applied } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
/**
 * GH #422 U7: the in-editor client for the paragraph field-spans READ, prepended ONLY to a text rewrite command whose meta carries bridgeFieldSpansRead (every other command stays byte-identical):
 *   __eoGh422FieldSpans(paragraph)   ONE docx.paragraph.fieldSpans.read/v1 read() through __eoBridgeRead, gated on the word /15 entry; any gate / capability / shape failure ->
 *   { ok: false, reason }, and the command refuses (named) BEFORE its first mutating call -- never a fallback to a direct internal call. The shape is checked HERE (an array of fields,
 *   each resolved field with integer run indexes), so the body never indexes into an unvalidated object.
 */
function gh422FieldSpansReadPrelude() {
  const CAP = BRIDGE_CAPABILITIES.DOCX_GH422_FIELDSPANS_READ;
  return `${BRIDGE_CLIENT_SRC}
  const __eoGh422FieldSpans = (paragraph) => {
    const r = __eoBridgeRead(${JSON.stringify(CAP.id)}, ${CAP.version}, ${JSON.stringify(DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_ENTRIES)}, { paragraph }, ${JSON.stringify(CAP.valueType)});
    if (!r.ok) return { ok: false, reason: r.reason };
    const v = r.value;
    const isIdx = x => Number.isInteger(x) && x >= 0;
    const okField = f => f && typeof f === 'object' && Number.isInteger(f.index) && (typeof f.unresolved === 'string' || (isIdx(f.beginRun) && isIdx(f.separateRun) && isIdx(f.endRun) && Array.isArray(f.codeRuns) && Array.isArray(f.resultRuns) && f.codeRuns.every(isIdx) && f.resultRuns.every(isIdx) && (f.nestedIn === null || Number.isInteger(f.nestedIn))));
    return v && typeof v === 'object' && v.paragraph === paragraph && isIdx(v.runCount) && Array.isArray(v.fields) && v.fields.every(okField) ? { ok: true, value: v } : { ok: false, reason: 'UNEXPECTED_SHAPE' };
  };
`;
}
/**
 * GH #441 U-AF2: the in-editor text box autofit client -- the SAME
 * client-only shape gh443U2LineEndsWriteClientOnly() above uses (its own commandBody re-resolves
 * {afterParagraph, ordinal} itself, never trusting a passed reference, so this prelude carries no
 * target-matching logic of its own).
 *   __eoGh441Af2TextboxAutofitWrite(fields)   the Bridge WRITE gate on the word /16 entry, then
 *   ONE docx.shape.textbox.autofit.write/v1 write() through __eoBridgeTextboxAutofitWrite. Never
 *   retried.
 */
function gh441Af2TextboxAutofitWriteClientOnly() {
  const W = BRIDGE_WRITES.TEXTBOX_AUTOFIT_WRITE;
  return `${BRIDGE_TEXTBOX_AUTOFIT_WRITE_CLIENT_SRC}
  const __eoGh441Af2TextboxAutofitWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeTextboxAutofitWrite(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true, autofit: w.autofit } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}
function gh485U3ReplaceBridgeWritePrelude() {
  const W = BRIDGE_WRITES.GROUP_CHILD_IMAGE_REPLACE_WRITE;
  return `${BRIDGE_CLIENT_SRC}${BRIDGE_WRITE_CLIENT_SRC}${BRIDGE_GROUP_CHILD_IMAGE_REPLACE_WRITE_CLIENT_SRC}
  const __eoGh485U3ReplaceWrite = (fields) => {
    const g = __eoBridgeWriteGate(${JSON.stringify(W.id)}, ${W.version}, ${JSON.stringify(DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_ENTRIES)});
    if (!g.ok) return { ok: false, stage: 'bridge-write-gate', reason: g.reason, mutation: 'NONE' };
    const w = __eoBridgeGroupChildImageReplace(g.bridge, ${JSON.stringify(W.id)}, fields);
    return w.ok ? { ok: true } : Object.assign({ stage: 'bridge-write' }, w);
  };
`;
}

/**
 * GH #474 review fix: this used to be inlined
 * inside `dispatch()`, built AFTER the `publicReceipt` branch's own `return` -- any command that
 * set BOTH `meta.publicReceipt` and `meta.sessionAuthor` (this card's own `insert_text_tracked`)
 * would dispatch with no `__sessionAuthor` prelude at all, and its own commandBody script would
 * throw a ReferenceError the first time it read `__sessionAuthor`. Extracted to a pure function so
 * `dispatch()` can compute it ONCE, before EVERY meta-branch (including `publicReceipt`), and so
 * it is unit-testable without a live DS session. `{ ok: false, outcome }` on a missing/unreliable
 * identity (GH #376's own contract, unchanged); `{ ok: true, prelude }` otherwise. The outcome name
 * is `session-author-identity-unavailable` -- GENERALIZED from GH #376's original
 * `comment-author-identity-unavailable` (a review correction): the reason is not specific to
 * comments, and a non-comment intent reaching this gate must not claim to be about one.
 */
function sessionAuthorPreludeOf(config) {
  const author = sessionUserOf(config);
  if (!author) return { ok: false, outcome: 'session-author-identity-unavailable' };
  return { ok: true, prelude: `const __sessionAuthor = Object.freeze(${JSON.stringify(author)});\n` };
}

/**
 * GH #453 B L1 (a LIVE finding: OPERATION_FAILED / DISPATCHED_OUTCOME_UNKNOWN
 * on a `markers.show` write): the SAME named, scoped lift dispatch()'s generic path already uses
 * for `rowStage` (table/row), mirroring the G12 clearStale trace -- the
 * chart-format.cjs commandBody's RAW `showMarker` field (already primitives-only, per
 * `__eoGh453BLineChartShowMarkerWrite`'s own contract: `{ok}` or `{ok:false, stage, reason,
 * mutation}`) is read off `result` and re-shaped defensively (never a blanket pass-through: only
 * the four NAMED, primitive-typed fields survive). Scoped to `family: 'chart-format'`,
 * `action: 'format_chart'` ONLY -- no other family's `result` is read this way. Pure,
 * unit-testable without a live DS session (the SAME reason `sessionAuthorPreludeOf` above and
 * `liftNoWriteReason` are their own functions, not inlined into `dispatch()`).
 */
function showMarkerLiftOf(command, result) {
  const isChartFormat = !!(command && command.meta && command.meta.family === 'chart-format' && command.meta.action === 'format_chart');
  const raw = isChartFormat && result && typeof result === 'object' ? result.showMarker : null;
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  return {
    ok: raw.ok === true,
    ...(typeof raw.stage === 'string' ? { stage: raw.stage } : {}),
    ...(typeof raw.reason === 'string' ? { reason: raw.reason } : {}),
    ...(typeof raw.mutation === 'string' ? { mutation: raw.mutation } : {}),
  };
}

/**
 * GH #453 C U2: the SAME named, scoped, primitives-only lift as showMarkerLiftOf above, for the two word /16 chart writes -- the chart-format.cjs commandBody's RAW `axisScale` / `barGap` Bridge-write results (`{ok}` or `{ok:false, stage, reason, mutation}`).
 * Scoped to `family: 'chart-format'`, `action: 'format_chart'` ONLY. Returns { axisScale?, barGap? } (each re-shaped to the four NAMED fields), {} when none.
 */
function chartScaleGapLiftOf(command, result) {
  const isChartFormat = !!(command && command.meta && ((command.meta.family === 'chart-format' && command.meta.action === 'format_chart') || (command.meta.family === 'chart-data' && command.meta.action === 'set_chart_data')));
  const out = {};
  if (!isChartFormat || !result || typeof result !== 'object') return out;
  for (const key of ['axisScale', 'barGap', 'chartData']) {
    const raw = result[key];
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) continue;
    out[key] = { ok: raw.ok === true, ...(typeof raw.stage === 'string' ? { stage: raw.stage } : {}), ...(typeof raw.reason === 'string' ? { reason: raw.reason } : {}), ...(typeof raw.mutation === 'string' ? { mutation: raw.mutation } : {}) };
  }
  return out;
}

/**
 * GH #293 L7: the name-targeted list members read -- per requested item text, its level (public GetNumbering), then ONE
 * docx.numbering.listMembers.read/v1 read() gated on the word /5 entry. Per text: the capability's value, { present: false } for an item
 * that is not numbered, or { unread: <reason> } (a gate / capability / search failure -- never a guessed set). Off /5 every text is
 * { unread: 'PATCH_VERSION_MISMATCH' }: the numbering family then fails closed.
 */
function buildListMembersQuery(texts) {
  const CAP = BRIDGE_CAPABILITIES.DOCX_LIST_MEMBERS_READ;
  return `
try {
${BRIDGE_CLIENT_SRC}  const doc = Api.GetDocument();
  const out = {};
  for (const t of ${JSON.stringify(texts)}) {
    let hits = [];
    // GH #506 (LIVE on the production Document Server /18, 2026-11-26): doc.Search(t)
    // finds every RANGE matching t, and the old filter kept a hit when THAT RANGE's own text equalled
    // t -- but a range is a SUBSTRING match, so when t is a PREFIX of another paragraph's text (e.g.
    // "GH506 custom decimal" / "GH506 custom decimalZero", or a real document's "Tetel 1" / "Tetel 10"),
    // the longer paragraph ALSO produces a range whose text is exactly t, giving 2 hits for a target
    // that is really unambiguous. The filter now matches the hit's OWN PARAGRAPH's FULL text (a
    // trailing line break stripped) against t, and hits are deduplicated per paragraph (a paragraph
    // whose text contains t more than once would otherwise still produce >1 hit for the SAME target).
    try {
      const raw = doc.Search(t, { MatchCase: true }) || [];
      const seen = new Set(); const matched = [];
      for (const r of raw) {
        const p0 = typeof r.GetParagraph === 'function' ? r.GetParagraph(0) : null;
        if (!p0 || typeof p0.GetText !== 'function') continue;
        const paraText = String(p0.GetText({ Numbering: false }) || '').replace(/[\\r\\n]+$/, '');
        if (paraText !== t || seen.has(p0)) continue;
        seen.add(p0); matched.push(p0);
      }
      hits = matched;
    } catch (e) { out[t] = { unread: 'search-threw' }; continue; }
    if (hits.length !== 1) { out[t] = { unread: hits.length ? 'target-ambiguous' : 'target-not-found' }; continue; }
    const p = hits[0];
    const lv = p && typeof p.GetNumbering === 'function' ? p.GetNumbering() : null;
    if (!lv) { out[t] = { present: false }; continue; }
    const level = typeof lv.GetLevelIndex === 'function' ? lv.GetLevelIndex() : null;
    if (!Number.isInteger(level)) { out[t] = { unread: 'level-unreadable' }; continue; }
    const r = __eoBridgeRead(${JSON.stringify(CAP.id)}, ${CAP.version}, ${JSON.stringify(DOCX_GH293L7_BRIDGE_RUNTIME_ENTRIES)}, { text: t, level }, ${JSON.stringify(CAP.valueType)});
    out[t] = r.ok ? r.value : { unread: r.reason };
  }
  return out;
} catch (err) { return { error: String(err) }; }
`;
}

/** A B18 command is ok ONLY when its body returned { ok: true } (the bridge receipt); anything else is a failed write the core re-reads. */
function b18DispatchResult(r) {
  const res = r && r.result;
  if (r && r.ok === true && res && res.ok === true) return { ok: true, dispatched: true, outcome: r.outcome, error: null };
  return { ok: false, dispatched: true, outcome: r && r.ok === true ? 'b18-bridge-write-failed' : (r && r.outcome) || 'b18-command-failed', evidence: res || null, error: (r && r.error) || null };
}

/**
 * GH #296: the same receipt rule for a public-API command whose body returns { ok: true } only when its own guards and the engine call passed.
 *
 * GH #474 v6 review fix (the v2 review's own prod LIVE finding: insert_text_tracked's own named
 * refusal reasons -- addtext-refused, track-on-threw, ... -- never reached the receipt, only the
 * generic DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH): write-tools.cjs's `failureOf()` promotes a
 * family's own named stage into the receipt's `dispatchStage` ONLY from a top-level `stage` field
 * on the dispatch result (or a nested `.evidence.stage`+`.evidence.mutation` pair, the Bridge-
 * write wrapper shape -- neither applied here). `plainDispatchResult()` (xlsx-driver.cjs) already
 * does this promotion for the XLSX "plain" dispatch path (GH #433 U2 v3); this is the SAME fix,
 * fixed at the SAME source layer, for every DOCX family that uses `meta.publicReceipt` (today:
 * accept_all_changes, reject_all_changes, insert_text_tracked) -- additive and backward-
 * compatible: a script result without its own `stage` field produces the BYTE-IDENTICAL object
 * as before.
 */
function receiptDispatchResult(r) {
  const res = r && r.result;
  if (r && r.ok === true && res && res.ok === true) return { ok: true, dispatched: true, outcome: r.outcome, error: null };
  return { ok: false, dispatched: true, outcome: r && r.ok === true ? 'public-receipt-refused' : (r && r.outcome) || 'public-receipt-command-failed', evidence: res || null, error: (r && r.error) || null, ...(res && typeof res === 'object' && typeof res.stage === 'string' ? { stage: res.stage } : {}) };
}

/**
 * M11.5e.4: the in-editor B21 client, prepended ONLY to a title/even header/footer command (every other command stays
 * byte-identical):
 *   __eoB21Variant(section)   ONE docx.section.variantState.read/v1 read() through __eoBridgeRead, gated on the word /3
 *                             entry; any gate/capability/shape failure -> null, and the command leaves the state
 *                             unmutated (the same contract an unreadable/unverified reader had before the cutover).
 */
function b21BridgeReadPrelude() {
  const CAP = BRIDGE_CAPABILITIES.DOCX_SECTION_VARIANT_STATE_READ;
  return `${BRIDGE_CLIENT_SRC}
  const __eoB21Variant = (section) => {
    const r = __eoBridgeRead(${JSON.stringify(CAP.id)}, ${CAP.version}, ${JSON.stringify(DOCX_B21_BRIDGE_READ_RUNTIME_ENTRIES)}, { section }, ${JSON.stringify(CAP.valueType)});
    if (!r.ok) return null;
    const v = r.value;
    return v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'evenAndOdd,titlePage' && typeof v.titlePage === 'boolean' && typeof v.evenAndOdd === 'boolean' ? v : null;
  };
`;
}

/** B21 runtime gate for the property query: an opt-out (`includeSectionVariantState: false`) or an unverified runtime
 * never runs the internal getters; the reason is reported in the flags. */
function sectionVariantQuery(request, runtimeId) {
  const wanted = !(request && request.includeSectionVariantState === false);
  const verified = internalGateOf(runtimeId).sectionVariant;
  return { sectionVariantState: wanted && verified, sectionVariantUnavailable: wanted ? 'runtime-not-verified' : 'not-requested' };
}

/** GH #428 B3 runtime gate for the property query, the SAME shape as sectionVariantQuery above: an
 * opt-out (`includeDocumentProtection: false`) or an unverified runtime never runs the Bridge read at
 * all -- the capability id does not even reach the generated script. The reason is reported in the
 * flags, consumed by propertyQuery's own fallback (`UNOBSERVABLE:<reason>`, never a guessed "not
 * protected"). */
function documentProtectionQuery(request, runtimeId) {
  const wanted = !(request && request.includeDocumentProtection === false);
  const verified = internalGateOf(runtimeId).documentProtectionBridge;
  return { documentProtectionState: wanted && verified, documentProtectionUnavailable: wanted ? 'runtime-not-verified' : 'not-requested' };
}

/** GH #481 U2b runtime gate for the property query, the SAME shape as documentProtectionQuery
 * above: an opt-out (`includeNoteNumbering: false`) or an unverified runtime never runs the
 * Bridge read at all. The reason is reported in the flags; note-numbering-write.cjs's own
 * classify()/verifyPrimitive() read this field and refuse a NAMED unobservable rather than guess. */
function noteNumberingQuery(request, runtimeId) {
  const wanted = !(request && request.includeNoteNumbering === false);
  const verified = internalGateOf(runtimeId).notesNumberingReadBridge;
  return { noteNumberingState: wanted && verified, noteNumberingUnavailable: wanted ? 'runtime-not-verified' : 'not-requested' };
}

/** The dispatch-side refusal (second line): a B18 numbering-removal command off the word /2+/3 list, a B21 variant-read
 * command off word /3, or the internal dependencies a command names that its runtime is not verified for. */
function internalWriteRefusal(command, runtime) {
  if (command && command.meta && command.meta.bridgeNumberingRemove === true && !B18_BRIDGE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'b18-bridge-write-runtime-not-proven', runtime, proven: B18_BRIDGE_WRITE_RUNTIMES };
  }
  if (command && command.meta && command.meta.bridgeStyleNextLink === true && !S4_BRIDGE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh292s4-bridge-write-runtime-not-proven', runtime, proven: S4_BRIDGE_WRITE_RUNTIMES };
  }
  // GH #507 U19: the SAME pre-dispatch, dispatched:false, NAMED refusal for the next/link CLEAR off the word /19 runtime.
  if (command && command.meta && command.meta.bridgeStyleNextLinkClear === true && !S19_BRIDGE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh507u19-bridge-clear-runtime-not-proven', runtime, proven: S19_BRIDGE_WRITE_RUNTIMES };
  }
  if (command && command.meta && command.meta.bridgeListDetach === true && !L7_BRIDGE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh293l7-bridge-write-runtime-not-proven', runtime, proven: L7_BRIDGE_RUNTIMES };
  }
  if (command && command.meta && command.meta.bridgeHyperlinkRemove === true && !GH378_BRIDGE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh378-bridge-write-runtime-not-proven', runtime, proven: GH378_BRIDGE_RUNTIMES };
  }
  if (command && command.meta && command.meta.bridgeSectionVariantRead === true && !B21_BRIDGE_READ_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'b21-bridge-read-runtime-not-proven', runtime, proven: B21_BRIDGE_READ_RUNTIMES };
  }
  // GH #485 U3 Unit C / G0 (review finding): the missing-capability outcome on an
  // off-/10 runtime was previously DISPATCHED_OUTCOME_UNKNOWN -- the Bridge-write-gate script
  // itself refuses correctly (ds-bridge.cjs's own __eoBridgeWriteGate, PATCH_VERSION_MISMATCH),
  // but only AFTER `state.mutated = true` already ran, so the generation bump made the refusal
  // look uncertain rather than a PROVEN non-write. The SAME shape as B18/S4/L7/GH378 above: a
  // pre-dispatch, dispatched:false, NAMED refusal, checked here BEFORE `state.mutated` is ever
  // touched for this command. NOT routed through primary.internalGate (the adapter-level pre-
  // filter GH486 U2 uses) -- that whitelist (inventory.cjs's own internalGateOf()) was never
  // widened for this key either; see the review finding above. This driver-level check does not depend
  // on it at all.
  if (command && command.meta && command.meta.bridgeGroupChildImageResize === true && !GH485_U3_GROUP_CHILD_IMAGE_RESIZE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh485u3-group-child-image-resize-runtime-not-proven', runtime, proven: GH485_U3_GROUP_CHILD_IMAGE_RESIZE_RUNTIMES };
  }
  if (command && command.meta && command.meta.bridgeGroupChildImageReplace === true && !GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh485u3-group-child-image-replace-runtime-not-proven', runtime, proven: GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIMES };
  }
  // GH #479 U11.2c-B: the SAME pre-dispatch, dispatched:false, NAMED refusal for the tracked hyperlink removal off the word /10 runtime (before `state.mutated` is touched).
  if (command && command.meta && command.meta.bridgeHyperlinkRemoveTracked === true && !GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh479u112cb-hyperlink-remove-tracked-runtime-not-proven', runtime, proven: GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIMES };
  }
  // GH #479 U11.2c-A: the SAME pre-dispatch, dispatched:false, NAMED refusal for the tracked hyperlink ADD off the word /10 runtime.
  if (command && command.meta && command.meta.bridgeHyperlinkAddTracked === true && !GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh479u112ca-hyperlink-add-tracked-runtime-not-proven', runtime, proven: GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIMES };
  }
  // GH #481 U2: the SAME pre-dispatch, dispatched:false, NAMED refusal for the footnote/endnote
  // numbering write off the word /10 runtime -- empty today (no Bridge candidate built/deployed).
  if (command && command.meta && command.meta.bridgeNotesNumberingWrite === true && !GH481_U2_NOTES_NUMBERING_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh481-notes-numbering-write-runtime-not-proven', runtime, proven: GH481_U2_NOTES_NUMBERING_WRITE_RUNTIMES };
  }
  // GH #488 U2: the SAME pre-dispatch, dispatched:false, NAMED refusal for the image docPr
  // alt/title write off the word /11 runtime -- empty today (no LIVE round on this family's own
  // product-side dispatch yet).
  if (command && command.meta && command.meta.bridgeImageAltTitleWrite === true && !GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh488-image-alttitle-write-runtime-not-proven', runtime, proven: GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIMES };
  }
  // GH #450 U2 (a): the SAME pre-dispatch, dispatched:false, NAMED refusal for the table row
  // exact-height write off the word /10 runtime.
  if (command && command.meta && command.meta.bridgeTableExactHeightWrite === true && !GH450_TABLE_EXACT_HEIGHT_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh450-table-exact-height-write-runtime-not-proven', runtime, proven: GH450_TABLE_EXACT_HEIGHT_RUNTIMES };
  }
  // GH #450 U2 (b): the SAME pre-dispatch, dispatched:false, NAMED refusal for the table
  // grid-sync write off the word /10 runtime.
  if (command && command.meta && command.meta.bridgeTableGridSyncWrite === true && !GH450_TABLE_GRID_SYNC_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh450-table-grid-sync-write-runtime-not-proven', runtime, proven: GH450_TABLE_GRID_SYNC_RUNTIMES };
  }
  // GH #453 U2: the SAME pre-dispatch, dispatched:false, NAMED refusal for the chart series marker
  // symbol/size write off the word /10 runtime.
  if (command && command.meta && command.meta.bridgeChartSeriesMarkerWrite === true && !GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh453-chart-series-marker-write-runtime-not-proven', runtime, proven: GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIMES };
  }
  // GH #443 U2: the SAME pre-dispatch, dispatched:false, NAMED refusal for the shape line
  // headEnd/tailEnd write off the word /12 runtime.
  if (command && command.meta && command.meta.bridgeLineEndsWrite === true && !GH443_U2_LINE_ENDS_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh443-u2-line-ends-write-runtime-not-proven', runtime, proven: GH443_U2_LINE_ENDS_WRITE_RUNTIMES };
  }
  // GH #453 "B": the SAME pre-dispatch, dispatched:false, NAMED refusal for the line chart group
  // marker switch write off the word /13 runtime.
  if (command && command.meta && command.meta.bridgeLineChartShowMarkerWrite === true && !GH453_B_LINE_GROUPMARKER_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh453-b-linechart-showmarker-write-runtime-not-proven', runtime, proven: GH453_B_LINE_GROUPMARKER_WRITE_RUNTIMES };
  }
  // GH #453 C U2: the SAME pre-dispatch, dispatched:false, NAMED refusals for the chart value-axis scale write and the clustered-column gap/overlap write off the word /16 runtime.
  if (command && command.meta && command.meta.bridgeChartAxisScaleWrite === true && !GH453_C_AXISSCALE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh453-c-chart-axisscale-write-runtime-not-proven', runtime, proven: GH453_C_AXISSCALE_WRITE_RUNTIMES };
  }
  if (command && command.meta && command.meta.bridgeChartBarGapWrite === true && !GH453_C_BARGAP_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh453-c-chart-bargap-write-runtime-not-proven', runtime, proven: GH453_C_BARGAP_WRITE_RUNTIMES };
  }
  // GH #466 U1-G8: the SAME pre-dispatch, dispatched:false, NAMED refusal for the table row cantSplit
  // write off the word /13 runtime.
  if (command && command.meta && command.meta.bridgeTableRowCantSplitWrite === true && !GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh466-table-row-cantsplit-write-runtime-not-proven', runtime, proven: GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIMES };
  }
  // GH #466 U1-G12: defensive -- the family sets this flag ONLY when it proved the /13 runtime; a flag on any other runtime is refused, named, before dispatch.
  if (command && command.meta && command.meta.bridgeSectionColumnsClearStaleWrite === true && !GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh466-section-columns-clearstale-write-runtime-not-proven', runtime, proven: GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIMES };
  }
  // GH #424 WRITE: the SAME pre-dispatch, dispatched:false, NAMED refusal for the section
  // page-numbering write off the word /14 runtime.
  if (command && command.meta && command.meta.bridgePageNumberingWrite === true && !GH424_PAGENUMBERING_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh424-pagenumbering-write-runtime-not-proven', runtime, proven: GH424_PAGENUMBERING_WRITE_RUNTIMES };
  }
  // GH #422 U7: defensive -- text.cjs sets this flag ONLY when it proved the /15 runtime; a flag on any other runtime is refused, named, before dispatch.
  if (command && command.meta && command.meta.bridgeFieldSpansRead === true && !GH422_U7_FIELDSPANS_READ_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh422-fieldspans-read-runtime-not-proven', runtime, proven: GH422_U7_FIELDSPANS_READ_RUNTIMES };
  }
  // GH #441 U-AF2: the SAME pre-dispatch, dispatched:false, NAMED refusal
  // for the text box autofit write off the word /16 runtime.
  if (command && command.meta && command.meta.bridgeTextboxAutofitWrite === true && !GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh441-af2-textbox-autofit-write-runtime-not-proven', runtime, proven: GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIMES };
  }
  // GH #453 D U2: the SAME pre-dispatch, dispatched:false, NAMED refusal for the chart data write off the word /18 runtime.
  if (command && command.meta && command.meta.bridgeChartDataWrite === true && !GH453_D_CHARTDATA_WRITE_RUNTIMES.includes(runtime)) {
    return { ok: false, dispatched: false, outcome: 'gh453-d-chart-data-write-runtime-not-proven', runtime, proven: GH453_D_CHARTDATA_WRITE_RUNTIMES };
  }
  const internal = command && command.meta && Array.isArray(command.meta.internal) ? command.meta.internal : [];
  const unverified = internal.filter(d => !(DOCX_INTERNAL_WRITE_RUNTIMES[d] || []).includes(runtime));
  return unverified.length ? { ok: false, dispatched: false, outcome: 'internal-docx-runtime-not-verified', runtime, dependencies: unverified } : null;
}

/**
 * Closes the browser; a browser.close() failure is REPORTED (local to this driver; the XLSX
 * driver has its own). GH #474 v2: `browser.close()` is raced against `closeTimeoutMs` -- if it
 * never settles (a wedged renderer), the underlying process is force-killed instead of leaving
 * the Node event loop blocked on a promise that will never resolve. `browser.process()` is
 * Playwright's own public accessor for the launched child process (null for some transports --
 * handled, never assumed present).
 */
async function closeBrowser(browser, { closeTimeoutMs = BROWSER_CLOSE_TIMEOUT_MS } = {}) {
  if (!browser) return { ok: true, detail: 'no-browser' };
  const closeAttempt = browser.close().then(() => ({ ok: true, detail: 'torn-down' }),
    err => ({ ok: false, detail: `browser-close-failed: ${String(err && err.message || err).slice(0, 160)}` }));
  let timedOut = false;
  let timer = null;
  const timeout = new Promise(resolve => { timer = setTimeout(() => { timedOut = true; resolve(null); }, closeTimeoutMs); });
  const raced = await Promise.race([closeAttempt, timeout]);
  // GH #474 v3 review fix: the timer handle was never captured/cleared on the common, successful
  // path -- a clean close() still left this setTimeout pending for the full closeTimeoutMs,
  // delaying the Node process's exit by up to that long on EVERY teardown, not only a wedged one.
  clearTimeout(timer);
  if (!timedOut) return raced;
  try {
    const proc = typeof browser.process === 'function' ? browser.process() : null;
    if (proc && typeof proc.kill === 'function') { proc.kill('SIGKILL'); return { ok: false, detail: 'browser-close-timed-out-force-killed' }; }
    return { ok: false, detail: 'browser-close-timed-out-no-process-handle' };
  } catch (err) { return { ok: false, detail: `browser-close-timed-out-kill-failed: ${String(err && err.message || err).slice(0, 160)}` }; }
}

/**
 * GH #271 (LIVE, g271c + probes 2026-10-20, a 424-block / 30-table document on DS 9.3.5): ONE propertyQuery callCommand
 * held the editor's main thread for 41 s before a write and 175 s after it (the same body repeated in one session:
 * 43 -> 121 -> 152 -> 222 -> 282 s). No websocket frame went out meanwhile, the Document Server dropped the socket, and
 * the write's save never started (forceSave precondition: socket-closed-while-saving) -- the edit was lost, fail-closed.
 * The hot parts are the paragraph loop and the table walk; the per-call growth is the editor's own (none of Search,
 * GetRange/GetTextPr, ToJSON or the bridge reads grows on its own -- measured), so the fix is not a cheaper call but a
 * yielding one: a LARGE document is read in TIME-BUDGETED slices (paragraphs from a cursor, then the document part with
 * the tables from a cursor), each its own callCommand, so the socket's heartbeat runs between them. Every slice reports
 * the document's fingerprint (element count, text length, FNV-1a of the text); slices that disagree make the whole read
 * UNOBSERVABLE -- never a stitched read of two document states. A small document keeps the single, unchanged body.
 */
const PROPERTY_SLICE_BUDGET_MS = 4000;
const PROPERTY_SLICE_MIN_PARAGRAPH_TAGS = 300;
function sliceOf(slice) {
  if (!slice) return null;
  if ((slice.part !== 'paragraphs' && slice.part !== 'document') || !Number.isInteger(slice.from) || slice.from < 0 || !Number.isInteger(slice.budgetMs) || slice.budgetMs < 1) throw new Error('propertyQuery: invalid slice');
  return { part: slice.part, from: slice.from, budgetMs: slice.budgetMs };
}
const SLICE_PRELUDE = sl => `  const __slice = ${JSON.stringify(sl)};
  const __t0 = Date.now();
  let __next = null;
  const __fp = () => { const s = String(doc.GetText(textOpts) || ''); let h = 2166136261; for (let x = 0; x < s.length; x += 1) { h ^= s.charCodeAt(x); h = Math.imul(h, 16777619); } return doc.GetElementsCount() + ':' + s.length + ':' + (h >>> 0).toString(16); };
  const __sliceTables = (list, f) => { const acc = []; for (let k = __slice.from; k < list.length; k += 1) { if (k > __slice.from && Date.now() - __t0 > __slice.budgetMs) { __next = k; break; } acc.push(f(list[k])); } return acc; };
`;
/** The HTML projection's paragraph tags (cell paragraphs included) -- the size that decides a sliced read. */
const paragraphTagsOf = html => (String(html).match(/<p[\s>]/gi) || []).length;

/**
 * W-B1920-C1 (word-bridge cutover): the numbering/table reads go through __eoBridgeRead, gated on the
 * served Word bundle's stable manifest identity (core/runtime-identity.cjs RUNTIMES.docx; owner decision (B), card
 * -- not on the editor URL's cache key. `PROPERTY_QUERY` stays exported (the same string).
 */
/**
 * `sectionVariantState` (default true): read the B21 section variant state (title-page / even-odd flags) through the
 * word /3 Bridge READ capability. When false the generated body does not contain the capability id at all and every
 * section reports `UNAVAILABLE:<sectionVariantUnavailable>` for both flags.
 * `documentProtectionState` (default true, GH #428 B3): read the document's own write-protection state through the
 * word /7 Bridge READ capability docx.document.protection.read/v1 -- document-scoped (read once, not per-section).
 * When false, or on an unverified runtime, or on ANY gate/capability/shape failure, the WHOLE field collapses to the
 * NAMED string `UNOBSERVABLE:<documentProtectionUnavailable>` (never a per-sub-field guess, and never a guessed
 * "not protected" -- the same whole-field fallback trackChanges already uses, not variant's per-flag one, because the
 * adapter-level gate this feeds must be able to tell "confirmed unprotected" apart from "could not confirm").
 */
/**
 * GH #450 U2: the OPT-IN per-table dimensions read (request.includeTableDimensions, set_table_dimensions classify / verify only): row heights, cell widths, the column grid (U2 (b)) and
 * the layout, through the PUBLIC ToJSON() of the row / cell / table only -- no internal model object (no Table / Row / Cell property) is touched. It is OFF in every other read, so a
 * document read that does not need the dimensions pays nothing. What is LIVE-measured (GH #451 U1b): cell.ToJSON() returns a JSON STRING whose ROOT is the cell property object { type
 * 'tableCellPr', ... }. NOT measured: the JSON keys of a row height (row.ToJSON(): a { type 'tableRowPr', trHeight { hRule, val } } root is the CANDIDATE shape), of a cell width (tcW
 * { type, w }), of the column grid (table.ToJSON().tblGrid, an array of millimetres -- the SAME key the word /11 Bridge grid-sync handler's own readback already trusts) and of the
 * layout (table.ToJSON().tblPr.tblLayout). Every sub-read that cannot be taken, or whose root is not the recognised kind, is a NAMED UNOBSERVABLE (never a guessed value, never read as
 * ABSENT); the walks are BOUNDED (a huge document reads its first rows / cells / tables and names the cap on the rest). The result leaves the page as a JSON STRING (dimensionsJson), see
 * the table read.
 */
const TABLE_DIMENSIONS_READ_JS = `
  let dimRowBudget = 400;
  let dimCellBudget = 2000;
  let dimTableBudget = 200;
  let dimGridBudget = 200; // GH #450 U2 (b): a SEPARATE cap from dimTableBudget -- the SAME per-sub-read-kind budgeting rowHeights/cellWidths already use, so reading the grid never halves the layout read's own headroom.
  function dimUnobs(e) { return 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
  function dimJson(obj, what) {
    if (typeof obj.ToJSON !== 'function') return 'UNOBSERVABLE:no-such-getter';
    const raw = obj.ToJSON();
    const parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
    return parsed && typeof parsed === 'object' ? parsed : 'UNOBSERVABLE:no-' + what;
  }
  function dimCellWidthOf(cellObj) {
    if (dimCellBudget <= 0) return 'UNOBSERVABLE:cell-width-cap';
    dimCellBudget -= 1;
    try {
      const pr = dimJson(cellObj, 'cell-pr');
      if (typeof pr === 'string') return pr;
      if (pr.type !== 'tableCellPr') return 'UNOBSERVABLE:cell-pr-shape';
      const w = pr.tcW;
      if (w === undefined || w === null) return null;
      if (typeof w !== 'object' || typeof w.type !== 'string' || typeof w.w !== 'number' || !Number.isFinite(w.w)) return 'UNOBSERVABLE:cell-width-shape';
      return { type: w.type, w: w.w };
    } catch (e) { return dimUnobs(e); }
  }
  function dimRowHeightOf(rowObj) {
    if (dimRowBudget <= 0) return 'UNOBSERVABLE:row-height-cap';
    dimRowBudget -= 1;
    try {
      const pr = dimJson(rowObj, 'row-pr');
      if (typeof pr === 'string') return pr;
      let box = null;
      if (pr.type === 'tableRowPr') box = pr;
      else if (pr.trPr && typeof pr.trPr === 'object') box = pr.trPr;
      else if (pr.pr && typeof pr.pr === 'object' && pr.pr.type === 'tableRowPr') box = pr.pr;
      if (!box) return 'UNOBSERVABLE:row-pr-shape';
      const h = box.trHeight;
      if (h === undefined || h === null) return null;
      if (typeof h !== 'object') return 'UNOBSERVABLE:row-height-shape';
      const val = h.val !== undefined ? h.val : h.value;
      if (!Number.isInteger(val)) return 'UNOBSERVABLE:row-height-unit';
      const rule = h.hRule !== undefined ? h.hRule : h.rule;
      // an OMITTED hRule is the OOXML default, atLeast (ECMA-376 Part 1, trHeight; the public SetHeight('atLeast') stores exactly that, LIVE)
      if (rule === undefined || rule === null || rule === 'atLeast') return { rule: 'atLeast', twips: val };
      if (rule === 'exact' || rule === 'auto') return { rule, twips: val };
      return 'UNOBSERVABLE:row-height-rule';
    } catch (e) { return dimUnobs(e); }
  }
  function dimLayoutOf(t) {
    if (dimTableBudget <= 0) return 'UNOBSERVABLE:layout-cap';
    dimTableBudget -= 1;
    try {
      const obj = dimJson(t, 'table-json');
      if (typeof obj === 'string') return obj;
      const tp = obj.tblPr;
      if (!tp || typeof tp !== 'object') return 'UNOBSERVABLE:no-tblPr';
      const l = tp.tblLayout;
      if (l === undefined || l === null) return null;
      const v = typeof l === 'object' ? (l.type !== undefined ? l.type : l.val) : l;
      return v === 'fixed' || v === 'autofit' ? v : 'UNOBSERVABLE:layout-value';
    } catch (e) { return dimUnobs(e); }
  }
  // GH #450 U2 (b): the stored column grid, through the SAME PUBLIC table.ToJSON().tblGrid
  // key the word /11 Bridge grid-sync handler re-reads after its own internal write (so the
  // product-side verify trusts the identical public surface the Bridge candidate itself was
  // measured against) -- each entry is millimetres on the wire, converted to twips here (+-1
  // twip rounding, the SAME mm<->twips round-trip every other table-dimensions sub-read uses).
  // GH488 U11 (zero LIVE finding): the word /11's own tblGrid entries failed THIS reader's
  // strict typeof-number check (UNOBSERVABLE:grid-value on every columnWidths round, even when
  // the write was correct) while the SAME public key's OWN Bridge grid-sync readback
  // (eoTableMmToTw(Number(stored[si]))) passed -- the bridge coerces, this reader did not. Matched
  // here, the SAME way: Number(mm) before the finite check, so a numeric STRING (the suspected
  // live shape) converts exactly like a number always did; a genuinely non-numeric entry is still
  // a named UNOBSERVABLE, now carrying the raw entry's own type + a short stringified form, so the
  // next live window can confirm (or rule out) the suspected shape directly from the receipt.
  // GH488 U12a (zero LIVE finding): U11's own diagnostic proved the live /11's tblGrid entries
  // are OBJECTS, not numeric strings -- String({}) is always the useless literal "[object
  // Object]", carrying nothing about the object's own shape. For an object entry the detail is
  // now its OWN JSON.stringify (bounded) PLUS its own key list, entirely PUBLIC (table.ToJSON()
  // only, no internal model -- the direct-internal-guard gate stays green). This is diagnosis
  // only: no named field of the object is read or trusted here yet -- the next live window
  // decides which key (if any) is the real width, and that read lands in a later unit.
  function dimGridValueDetail(raw) {
    if (raw !== null && typeof raw === 'object') {
      let s; try { s = JSON.stringify(raw); } catch (e) { s = 'unstringifiable'; }
      let k; try { k = JSON.stringify(Object.keys(raw)); } catch (e) { k = '[]'; }
      return (typeof s === 'string' ? s.slice(0, 120) : 'unstringifiable') + ':keys=' + k;
    }
    return String(raw).slice(0, 40);
  }
  function dimGridOf(t) {
    if (dimGridBudget <= 0) return 'UNOBSERVABLE:grid-cap';
    dimGridBudget -= 1;
    try {
      const obj = dimJson(t, 'table-json');
      if (typeof obj === 'string') return obj;
      const g = obj.tblGrid;
      if (g === undefined || g === null) return null;
      if (!Array.isArray(g)) return 'UNOBSERVABLE:grid-shape';
      const out = [];
      for (let i = 0; i < g.length; i += 1) {
        const raw = g[i];
        // GH488 U13 (zero LIVE finding, two independent sources agreeing -- the bridge's own
        // publicGridFirst and the product verify path): the live /11's table.ToJSON().tblGrid
        // entry is { w, type: 'gridCol' }, and its own w is ALREADY twips on the wire, never
        // millimetres -- the SAME mm<->twips conversion below would double-convert it. The
        // plain-number shape (never measured on /11 to actually occur, only ever a FIXTURE/older
        // runtime assumption) is UNCHANGED by this unit.
        if (raw !== null && typeof raw === 'object' && raw.type === 'gridCol' && typeof raw.w === 'number' && Number.isFinite(raw.w)) {
          out.push(raw.w);
          continue;
        }
        // only number/string are coerced -- Number(null)===0 and Number([])===0 would otherwise
        // read a genuinely wrong-shaped entry as a silent, finite zero.
        const mm = (typeof raw === 'number' || typeof raw === 'string') ? Number(raw) : NaN;
        if (!Number.isFinite(mm)) return 'UNOBSERVABLE:grid-value:' + typeof raw + ':' + dimGridValueDetail(raw);
        out.push(Math.round(mm * 1440 / 25.4));
      }
      return out;
    } catch (e) { return dimUnobs(e); }
  }
  function tblDimensionsOf(t) {
    try {
      const rows = [];
      for (let r = 0; r < t.GetRowsCount(); r += 1) {
        const row = t.GetRow(r);
        const cells = [];
        for (let c = 0; c < row.GetCellsCount(); c += 1) cells.push({ width: dimCellWidthOf(row.GetCell(c)) });
        rows.push({ height: dimRowHeightOf(row), cells });
      }
      return { rows, layout: dimLayoutOf(t), grid: dimGridOf(t) };
    } catch (e) { return dimUnobs(e); }
  }
`;

function propertyQuery({ sectionVariantState = true, sectionVariantUnavailable = 'not-requested', documentProtectionState = true, documentProtectionUnavailable = 'not-requested', noteNumberingState = true, noteNumberingUnavailable = 'not-requested', numberingFormat = false, includeComments = false, includeCoreProperties = false, includeTableDimensions = false, slice = null } = {}) {
  const sl = sliceOf(slice);
  const unavailable = JSON.stringify(`UNAVAILABLE:${sectionVariantUnavailable}`);
  const variantFields = sectionVariantState ? '...variant(sec, index)' : `titlePage: ${unavailable}, evenAndOdd: ${unavailable}`;
  const protectionUnavailable = JSON.stringify(`UNOBSERVABLE:${documentProtectionUnavailable}`);
  const noteNumUnavailable = JSON.stringify(`UNAVAILABLE:${noteNumberingUnavailable}`);
  const noteNumberingField = noteNumberingState ? 'noteNumbering: noteNumbering(sec, index)' : `noteNumbering: { footnote: ${noteNumUnavailable}, endnote: ${noteNumUnavailable} }`;
  return `
try {
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
${sl ? SLICE_PRELUDE(sl) : ''}  // A call that may throw, NAMED: the field becomes 'UNOBSERVABLE:<call>: <message>' instead of the throw aborting the WHOLE read (the outer catch returns { error } and every paragraph's rich entry, the
  // bookmark list included, is lost -- g266v1 ROUND4B). null still means 'absent', [] 'empty'; an unreadable field is this named string.
  const named = (what, f) => { try { return f(); } catch (e) { return 'UNOBSERVABLE:' + what + ': ' + String((e && e.message) || e).slice(0, 80); } };
  // GH #313 R2 (LIVE-measured, zero, mini-probe PASS,
  // test/live/docx-gh313-section-index-probe.live.cjs): a section's own 0-based position, by VALUE
  // (the GetPrevious() chain length), NOT by identity -- paragraph.GetSection() returns a fresh,
  // never-equal wrapper per call, so comparing two separately-obtained section objects with === is
  // unsafe (the closingBlockIndex field removed earlier for exactly this reason). A plain integer
  // chain-walk, one call per paragraph, has no cross-call comparison and is safe. Confirmed
  // monotonic and in agreement with doc.GetSections() array order on a real DS.
  const sectionIndexOf = sec => {
    try {
      let k = 0; let s = sec; let guard = 0;
      while (s && typeof s.GetPrevious === 'function') {
        const p = s.GetPrevious();
        if (!p) break;
        k += 1; s = p;
        if (++guard > 1000) return 'UNOBSERVABLE:section-chain-guard';
      }
      return k;
    } catch (e) { return 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
  };
  // The DS Bridge client (fail-closed, no fallback): the two Word read capabilities this driver
  // now depends on for list-level format and table grid -- no internal fallback on any failure.
${BRIDGE_CLIENT_SRC}  const rd = (cap, args, diag) => { const r = __eoBridgeRead(cap.id, cap.version, ${JSON.stringify(ACCEPTED_RUNTIMES.docx)}, args, cap.valueType); if (diag && r.ok !== true) diag.reason = r.reason; return r.ok ? r.value : null; };
  // The generic bridge client only checks typeof value === 'object' -- not the PER-CAPABILITY field
  // shape. A malformed/unexpected result (ok:true with the wrong shape) must still fail closed here.
  const validNumbering = v => {
    if (!v || typeof v !== 'object') return false;
    if (v.present === false) return true;
    if (v.present !== true) return false;
    const lf = v.levelFormats;
    return (v.level === null || Number.isInteger(v.level)) && (v.numId === null || typeof v.numId === 'string')
      && (lf === null || (Array.isArray(lf) && lf.length === 9 && lf.every(x => x === null || Number.isInteger(x))));
  };
  // W-08: colour's return shape, MEASURED (docx-w08-getcolor-shape-probe), not
  // guessed -- the first hypothesis's speculative branches (GetRGB as number/string, GetR/G/B,
  // bare r/g/b properties) are gone. GetColor() on a run with no explicit colour answers null,
  // a DEFINED, observable state ('auto'), not an unread one; after a write it answers an ApiColor
  // object whose IsAutoColor() / GetHex() are the measured reads. undefined (the getter itself
  // absent) stays unread -- the key is never set, never guessed.
  const colorHex = col => {
    if (col === undefined) return undefined;
    if (col === null) return 'auto';
    if (typeof col.IsAutoColor === 'function' && col.IsAutoColor()) return 'auto';
    if (typeof col.GetHex === 'function') {
      const h = String(col.GetHex() || '').replace('#', '');
      if (/^[0-9a-fA-F]{6}$/.test(h)) return '#' + h.toUpperCase();
    }
    return undefined;
  };
  // GH #416 U3c: every ApiTextPr getter RECOMPUTES in the settled editor state (LIVE U3b rounds 3-4: ~1.6 ms per call, 11 getters per run,
  // against ~0.04 ms for ONE public ApiTextPr.ToJSON()). The run loop below reads ONE ToJSON() per run and takes each value from it through
  // this TYPE-GUARDED map; a field the JSON does not give (absent, another type, an unparsable string, ToJSON missing or throwing) falls back
  // to the CURRENT getter, call for call -- the output rf is the same. LIVE-measured on a formatting-rich fixture with inherited (paragraph /
  // run style) formatting: 1608/1608 compared pairs equal, 0 differing. The colour is { auto, r, g, b }: it is shown to colorHex above through
  // an object with the two methods colorHex asks for, so the normalisation stays the one place. No internal engine method is used.
  const TJ_RUN_MAP = {
    GetBold: ['boolean', ['b']], GetItalic: ['boolean', ['i']], GetUnderline: ['boolean', ['u']], GetStrikeout: ['boolean', ['strike']],
    GetFontFamily: ['string', ['rFonts.ascii', 'fontFamily.name']], GetFontSize: ['number', ['sz']], GetLanguage: ['string', ['lang.val']],
    GetHighlight: ['string', ['highlight']], GetVertAlign: ['string', ['vertAlign']], GetSpacing: ['number', ['spacing']],
  };
  const tjPick = (o, path) => { let x = o; for (const key of path.split('.')) { if (x === null || x === undefined || typeof x !== 'object') return undefined; x = x[key]; } return x; };
  const tjByte = n => (Number.isInteger(n) && n >= 0 && n <= 255 ? n.toString(16).padStart(2, '0') : null);
  const tjValue = (o, m) => {
    if (m === 'GetColor') {
      const c = o.color;
      if (!c || typeof c !== 'object' || typeof c.auto !== 'boolean') return undefined;
      const h = [tjByte(c.r), tjByte(c.g), tjByte(c.b)];
      if (h.some(x => x === null)) return undefined;
      const hex = '#' + h.join('');
      return { IsAutoColor: () => c.auto === true, GetHex: () => hex };
    }
    const spec = TJ_RUN_MAP[m];
    if (!spec) return undefined;
    for (const path of spec[1]) { const v = tjPick(o, path); if (v !== undefined && v !== null && typeof v === spec[0]) return v; }
    return undefined;
  };
  const runTextPrReader = rp => {
    let o = null;
    try { if (rp && typeof rp.ToJSON === 'function') { let j = rp.ToJSON(); if (typeof j === 'string') j = JSON.parse(j); if (j && typeof j === 'object') o = j; } } catch (_) { o = null; }
    return m => {
      if (o) { const v = tjValue(o, m); if (v !== undefined) return v; }
      return rp && typeof rp[m] === 'function' ? rp[m]() : undefined;
    };
  };
  const out = [];
  const searchFailures = [];
  // GH #289 (LIVE probes 2-3, docs/evidence/gh289-*-hidden-content-20261021.json): a PAGE field reads as a run with EMPTY
  // text and an image's run carries no text either, so the run classes alone call a paragraph "plain" -- a full
  // replacement (header/footer, table cell) dropped the field / the image silently. The paragraph's public ToJSON()
  // names them (pgNum, paraDrawing, image ...): every content type outside the plain set, sorted; a throwing /
  // unparsable read -> ['UNREAD'] (the caller refuses).
  const PLAIN_PARAGRAPH_TYPES = ['paragraph', 'paraPr', 'endRun', 'run', 'textPr'];
  // GH #422 v13 (the review decision's own LIVE ToJSON path measurement, a real section-break
  // paragraph on prod): a paragraph's own pPr key carries its section properties at
  // pPr.sectPr -- when that section has a header/footer, sectPr's own subtree embeds the
  // HEADER'S/FOOTER'S full content (its own nested paragraphs, 'hdr'/'docContent' ToJSON types,
  // depth enough to trip TOO_DEEP) -- none of that is THIS paragraph's own inline content, it is
  // the content of a DIFFERENT part of the document that merely happens to be reachable through
  // this paragraph's own sectPr. The fix walks every OTHER key as before, but for pPr adds AT
  // MOST ONE marker (the sectPr's own type, if a sectPr is present) and never descends into it.
  const NEVER_DESCEND_KEYS = new Set(['pPr']);
  // A footnote/endnote REFERENCE is a marker in THIS paragraph; the content it points at belongs
  // to the note's own paragraph, never this one's -- same reasoning as pPr above, but keyed on
  // the node's own type (the reference node itself, not a fixed key name), since the ToJSON
  // shape nests the reference under a run, not under a fixed key.
  const REFERENCE_ONLY_TYPES = new Set(['footnoteRef', 'endnoteRef']);
  // GH #422 v14 (the review decision's own LIVE path on a real footnote/endnote reference
  // paragraph): a footnote/endnote's OWN CONTENT is reachable a second way, through the run's
  // own 'footnotes'/'endnotes' key (sibling of the 'content' key that holds the footnoteRef/
  // endnoteRef node above) -- NOT only through REFERENCE_ONLY_TYPES, which stops descent into
  // the reference node itself but does not touch this sibling key. Unlike NEVER_DESCEND_KEYS
  // (pPr), no marker is extracted here: the paragraph already carries 'footnoteRef'/'endnoteRef'
  // from the reference node itself, so a second marker would be redundant, not informative. The
  // measured path (content/[1]/footnotes/[0] :: endnote, with the note's own sectPr/hdr/
  // docContent/footnoteNum nested arbitrarily deep inside) showed this leaking 'hdr', 'docContent',
  // 'TOO_DEEP', 'footnoteNum', 'endnote' and the note's own section-break type into what should
  // have been a plain reference paragraph's inline set.
  const NOTE_CONTENT_KEYS = new Set(['footnotes', 'endnotes']);
  // GH #422 v16 (the review's own LIVE finding, a large doc with a footnote-reference paragraph:
  // the SAME paragraph shape reads ['footnoteRef'] on a normal doc and ['UNREAD'] on the large
  // one -- size- or state-dependent, cause unknown). 'UNREAD' alone does not say WHICH of the
  // three steps failed (the engine's own ToJSON call, JSON.parse of a string result, or this
  // file's own walk) -- each gets its OWN catch now, so the next run names the stage. The
  // returned ARRAY is byte-identical to before in every failure case (always exactly ['UNREAD']):
  // four call sites read this return value (the table-cell Set-union chief among them), and
  // widening the array itself would leak a diagnostic string into THEIR output too (the
  // includes('UNREAD') gates in families/text.cjs would also silently stop matching a longer
  // string). The optional diag out-param carries the stage/detail SIDE-CHANNEL instead, for the
  // one call site (the main paragraph read, below) that surfaces it to the caller. NO backtick
  // anywhere in this function or its comments: this whole region is itself embedded in an outer
  // template literal (the generated script body), where a literal backtick ends it early.
  function inlineTypesOf(e, diag) {
    let raw;
    try { raw = e.ToJSON(false, false); }
    catch (err) { if (diag) { diag.stage = 'TOJSON'; diag.detail = String(err && err.message || err).slice(0, 80); } return ['UNREAD']; }
    let o;
    try { o = typeof raw === 'string' ? JSON.parse(raw) : raw; }
    catch (err) { if (diag) { diag.stage = 'PARSE'; diag.detail = String(err && err.message || err).slice(0, 80); } return ['UNREAD']; }
    if (!o || typeof o !== 'object') { if (diag) diag.stage = 'NOT_OBJECT'; return ['UNREAD']; }
    try {
      const seen = new Set();
      const walk = (v, depth) => {
        if (!v || typeof v !== 'object') return;
        if (depth > 12) { seen.add('TOO_DEEP'); return; }
        if (typeof v.type === 'string' && !PLAIN_PARAGRAPH_TYPES.includes(v.type)) seen.add(v.type);
        if (typeof v.type === 'string' && REFERENCE_ONLY_TYPES.has(v.type)) return;
        for (const k of Object.keys(v)) {
          if (NOTE_CONTENT_KEYS.has(k)) continue;
          if (NEVER_DESCEND_KEYS.has(k)) {
            const sect = v[k] && typeof v[k] === 'object' ? v[k].sectPr : undefined;
            if (sect && typeof sect === 'object' && typeof sect.type === 'string') seen.add(sect.type);
            continue;
          }
          walk(v[k], depth + 1);
        }
      };
      walk(o, 0);
      return [...seen].sort();
    } catch (err) { if (diag) { diag.stage = 'WALK'; diag.detail = String(err && err.message || err).slice(0, 80); } return ['UNREAD']; }
  }
  // GH #422 S1 v2 (CORRECTED, the card's own U3 review, point 1, a REAL prod node from a live
  // run's own output): a SIMPLE field (<w:fldSimple>, GH #289's own 'pgNum' ToJSON class) carries
  // NO 'fldSimple' GetClassType anywhere on its paragraph's own children (confirmed LIVE:
  // GetClassType there is only ever 'run') and NO readable instruction text either -- kind:
  // 'simple', instr: null, named rather than guessed; one entry per pgNum node (a paragraph can
  // carry more than one page-number-shaped field). A COMPLEX field (<w:fldChar>+<w:instrText>)
  // surfaces BOTH the 'fldChar' and 'instrText' ToJSON type keys; its instruction text is read
  // from the instrText node's OWN 'instr' key -- v1's '.Value' guess ("the same key
  // GetReviewReport().ToJSON() uses") was WRONG, confirmed against a real engine node
  // ({"type":"instrText","instr":"DATE \\* MERGEFORMAT"}); '.Text'/'.text' stay as a defensive
  // fallback below '.instr', 'null' if none match (never guessed). One entry PER instrText node,
  // never concatenated across nodes -- v1's join('') silently merged TWO DIFFERENT fields in one
  // paragraph (e.g. the TOC's own PAGEREF entry next to another field) into one string (the
  // actual regression this caused: S3's rewrite-target-holds-field never fired on a field-holding
  // paragraph, because instr was always '', so instrParts.length
  // was always 0). The engine's own fldChar begin/separate/end boundary KEY has not been
  // LIVE-confirmed from this agent's vantage point (no source-level access to the engine's own
  // ToJSON serializer here) -- so a SINGLE complex field whose instruction text is split across
  // MORE THAN ONE instrText run (a known OOXML possibility, not yet measured on this card) would
  // still read as more than one entry here; a future LIVE round should confirm whether that
  // pattern occurs and, if so, settle the exact charType key so entries can be grouped by field
  // rather than by node. 'result' (the field's own cached/rendered value) remains NOT
  // independently confirmed -- NEM-MERT, left null.
  // GH #422 next version (the card's own LARGE-run LIVE finding -- the SAME paragraph shape
  // whose ToJSON() throws on a null Id for inlineTypesOf's own call ALSO feeds this function's
  // own, SEPARATE ToJSON() call on the SAME element -- this function's old single catch-all
  // swallowed that into a silent empty array, indistinguishable from "this paragraph genuinely
  // has no fields". Fixed to the SAME three-stage, named discipline inlineTypesOf already
  // follows (TOJSON/PARSE/WALK), via the SAME optional diag out-param convention -- null
  // (never an empty array) on any failure, so inventory.cjs's existing Array.isArray(h.fields)
  // guard already treats it as unconfirmed, the same way a missing/malformed shape already is.
  function fieldSummaryOf(e, diag) {
    let raw;
    try { raw = e.ToJSON(false, false); }
    catch (err) { if (diag) { diag.stage = 'TOJSON'; diag.detail = String(err && err.message || err).slice(0, 80); } return null; }
    let o;
    try { o = typeof raw === 'string' ? JSON.parse(raw) : raw; }
    catch (err) { if (diag) { diag.stage = 'PARSE'; diag.detail = String(err && err.message || err).slice(0, 80); } return null; }
    if (!o || typeof o !== 'object') { if (diag) diag.stage = 'NOT_OBJECT'; return null; }
    try {
      const out = [];
      const walk = (v, depth) => {
        if (!v || typeof v !== 'object' || depth > 12) return;
        if (v.type === 'pgNum') out.push({ kind: 'simple', instr: null, result: null });
        if (v.type === 'instrText') {
          const cand = typeof v.instr === 'string' ? v.instr : (typeof v.Value === 'string' ? v.Value : (typeof v.Text === 'string' ? v.Text : (typeof v.text === 'string' ? v.text : null)));
          out.push({ kind: 'complex', instr: cand, result: null });
        }
        for (const k of Object.keys(v)) walk(v[k], depth + 1);
      };
      walk(o, 0);
      return out;
    } catch (err) { if (diag) { diag.stage = 'WALK'; diag.detail = String(err && err.message || err).slice(0, 80); } return null; }
  }
  const n = doc.GetElementsCount();
${sl ? `  for (let i = ${sl.part === 'paragraphs' ? sl.from : 'n'}; i < n; i += 1) {\n    if (i > __slice.from && Date.now() - __t0 > __slice.budgetMs) { __next = i; break; }\n` : '  for (let i = 0; i < n; i += 1) {\n'}    const el = doc.GetElement(i);
    if (!el || typeof el.GetClassType !== 'function' || el.GetClassType() !== 'paragraph') continue;
    const text = String(el.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '');
    if (!text.trim()) continue;
    // GH #469 (Track Changes 2/10, parent #467): the paragraph's own engine-native internal id
    // (ApiParagraph.GetInternalId()), measured LIVE stable across a reopen and a later edit
    // (docx-gh469-identify-probe.live.cjs v2: the paragraph-internal ids stayed the same after
    // both a reopen-without-edit round and a round with a NEW tracked change added by a
    // different author) -- used by read_tracked_changes (read-tools.cjs) as the
    // paragraph component of its derived stable identifier, since a content-based fingerprint
    // (inventory.cjs's own locator.fingerprint) would shift as more tracked changes accumulate
    // in the SAME paragraph, which this identifier must not do. Read the SAME defensive way every
    // other possibly-absent getter in this file is (read1/readStr above): 'UNOBSERVABLE:no-such-
    // getter' if the method does not exist, 'UNOBSERVABLE:<message>' on a throw -- never a guessed
    // value. GetInternalId()'s public-API status is UNCONFIRMED (the probe only checked that it
    // is a function before calling it), the same caution read_tracked_changes keeps by never
    // trusting an UNOBSERVABLE string as a stable id component.
    let engineInternalId;
    try { engineInternalId = typeof el.GetInternalId === 'function' ? String(el.GetInternalId()) : 'UNOBSERVABLE:no-such-getter'; } catch (e) { engineInternalId = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    // W1.1: the paragraph's runs, needle-free -- text, offset and the EFFECTIVE text properties of
    // each run's own range (a run is uniform by definition; measured live 2026-09-24, probe 2:
    // run.GetTextPr() is DIRECT only, run.GetRange().GetTextPr() resolves inheritance). Any non-run
    // child is counted: then the run list does not cover the paragraph and no range claim is made.
    const runs = [];
    let nonRunChildren = 0;
    let offset = 0;
    const k = typeof el.GetElementsCount === 'function' ? el.GetElementsCount() : -1;
    if (k < 0) nonRunChildren = -1;
    for (let j = 0; j < k; j += 1) {
      let child;
      try { child = el.GetElement(j); } catch (_) { nonRunChildren += 1; continue; }   // a child that cannot be fetched is a non-run child: no range claim, the rest of the read goes on
      if (!child || typeof child.GetClassType !== 'function' || child.GetClassType() !== 'run' || typeof child.GetRange !== 'function') { nonRunChildren += 1; continue; }
      const t = String(child.GetText(textOpts) || '');
      const rr = child.GetRange();
      const rp = rr && typeof rr.GetTextPr === 'function' ? rr.GetTextPr() : null;
      const rget = runTextPrReader(rp);
      const rf = {};
      for (const [key, m] of [['bold', 'GetBold'], ['italic', 'GetItalic'], ['underline', 'GetUnderline'], ['strike', 'GetStrikeout']]) { const v = rget(m); if (typeof v === 'boolean') rf[key] = v; }
      const ff = rget('GetFontFamily'); if (ff) rf.fontFamily = String(ff);
      const fs = rget('GetFontSize'); if (fs !== undefined && fs !== null && Number.isFinite(Number(fs))) { const v = Number(fs); rf.fontSize = v / 2; }
      const lg = rget('GetLanguage'); if (lg) rf.language = String(lg);
      // GH #427 (U2a): noProof has no CONFIRMED public setter (LIVE: SetNoProof/SetSpellCheckingLang
      // both no-such-method on a real ApiTextPr instance) -- but GET and SET are not guaranteed
      // symmetric, so a TARGETED getter probe is tried here regardless, named the SAME way every
      // other possibly-absent getter in this file is (see engineInternalId above): a real boolean
      // when the getter exists, the UNOBSERVABLE sentinel when it does not -- never a silently
      // missing field.
      let np;
      try { np = rp && typeof rp.GetNoProof === 'function' ? !!rp.GetNoProof() : 'UNOBSERVABLE:no-public-getter'; } catch (e) { np = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
      rf.noProof = np;
      // W-08 (internal tracker): highlight / vertAlign read back as plain strings; colour via the
      // shared colorHex normalizer (never a raw object crosses the frame boundary).
      const col = colorHex(rget('GetColor')); if (col) rf.color = col;
      const hl = rget('GetHighlight'); if (hl) rf.highlight = String(hl);
      const va = rget('GetVertAlign'); if (va) rf.vertAlign = String(va);
      // GH #318: characterSpacing through the SAME rget (run.GetRange().GetTextPr(), the "resolves
      // inheritance" accessor, see the W1.1 comment above) this loop already uses for every other
      // TEXT_KEY -- previously missing here, which is why a range/matchText format_text write on
      // characterSpacing was always FAIL_CLOSED (range-terminal-property-unobservable in families/
      // formatting.cjs's rangeState()/charFormats(), the only consumer of this rf object).
      // (LIVE-measured, zero, test/live/gh318-run-range-textpr-spacing-probe.live.cjs): on all 5 grid
      // points (-2/0/1/3/6 pt) this accessor's GetSpacing() AGREES with the DIRECT run.GetTextPr()
      // accessor gh315-318's own probe already proved -- both give v*20 twips. The /20 conversion is
      // the SAME one the paragraph-level props reader above and formatting.cjs's write side already
      // use (not reinvented). LIVE-measured on the GH #479 track-changes harness as well: a run whose
      // characterSpacing was never explicitly written reads 0 through this accessor, and a
      // range-targeted characterSpacing write on it is verified (track mode off and on). The same
      // Number.isFinite guard as fontSize above: a non-numeric/absent getter leaves
      // the key out of rf entirely, so an unobservable run still FAILS CLOSED, named, same as before.
      const cs = rget('GetSpacing'); if (cs !== undefined && cs !== null && Number.isFinite(Number(cs))) { const v = Number(cs); rf.characterSpacing = v / 20; }
      runs.push({ text: t, start: offset, end: offset + t.length, format: rf });
      offset += t.length;
    }
    // Wave 2 (list family) -> W-B1920-C1 cutover: the paragraph's numbering through
    // docx.numbering.levelFormat.read/v1 ONLY. The bridge's own implementation already re-derives
    // the public level (ApiNumberingLevel.GetLevelIndex) and the internal NumPr.NumId it used to
    // read here directly -- this driver no longer touches the internal per-level format reader at
    // all, and a bridge failure (any of its five fail-closed gates, or the capability's own refusal) leaves
    // numbering unread (null), never a guessed default and never a direct-internal fallback.
    // GH #422 next version (the LARGE run's own LIVE finding: 14
    // list-intent failures named only "list-state-unreadable" -- families/list.cjs's own
    // listState() sets that reason whenever numbering comes back null, with no visibility into
    // WHICH of __eoBridgeRead's own named gates refused the read, or whether validNumbering()
    // itself rejected a malformed value). rd()'s own diag out-param (additive, backward
    // compatible with the other two call sites that pass none) now carries the bridge's own
    // reason (BRIDGE_UNAVAILABLE/BRIDGE_VERSION_MISMATCH/RUNTIME_VERSION_MISMATCH/
    // PATCH_VERSION_MISMATCH/CAPABILITY_MISSING/CAPABILITY_VERSION_MISMATCH/BRIDGE_THREW/
    // UNEXPECTED_SHAPE/BRIDGE:<engine reason>) whenever the bridge call itself did not succeed --
    // never present when the bridge succeeded but validNumbering() rejected the VALUE shape (a
    // different failure mode, named separately below), and never a substitute for numbering.
    const numberingDiag = {};
    const numReq = rd(${JSON.stringify(BRIDGE_CAPABILITIES.DOCX_LIST_LEVEL_FORMAT_READ)}, { paragraph: i }, numberingDiag);
    const numbering = validNumbering(numReq) ? numReq : null;
    const numberingUnreadable = numbering === null ? (numberingDiag.reason || (numReq !== null ? 'VALUE_SHAPE_INVALID' : null)) : null;
${numberingFormat ? `    // W-07 (M7 backlog, numbering pattern/start): the OWN level's fine-grained format, through
    // the PUBLIC ApiNumbering.ToJSON() -- no internal dependency (measured live, W07-1d/W07-3
    // probes: ToJSON is present on every CreateNumbering() instance). The level index comes from
    // the bridge read above. Shape per the LIVE evidence:
    // abstractNum.<id>.lvl[ownLevel] = { numFmt: { val }, lvlText, suff, lvlJc, start, ... }
    // -- every field read on its own, absent/wrong-shape = unread, never guessed. The start
    // key is PRESENT only when explicitly set via SetStart(n); it is ABSENT on a
    // default-level numbering even though the SAVED FILE implicitly writes w:start=1 there --
    // absence was first read as UNREAD; the W07-7 measurement below settles it as 1 (start only).
    let numFormat = null;
    let numAbstract = null;
    if (numbering && numbering.present === true) {
      try {
        const lv = typeof el.GetNumbering === 'function' ? el.GetNumbering() : null;
        const num = lv && typeof lv.GetNumbering === 'function' ? lv.GetNumbering() : null;
        // LIVE run1 (a REAL bug the vm-test did not catch): ApiNumbering.ToJSON() returns a JSON
        // STRING, not an object -- the W-04 driver's tblFormatOf parses it the same way. Treating
        // the raw return as an object left the format field permanently null.
        const raw = num && typeof num.ToJSON === 'function' ? num.ToJSON() : null;
        const tj = typeof raw === 'string' ? JSON.parse(raw) : raw;
        const abs = tj && tj.abstractNum && typeof tj.abstractNum === 'object' ? Object.values(tj.abstractNum)[0] : null;
        // GH #293 N5 (LIVE, docs/evidence/gh293-n5-word-shared-abstractnum-public-recognition-20261022.json): the abstractNum key IS the
        // definition's identity -- two lists with their own numId on ONE abstractNum (Word's shape) answer the same key, an
        // independent list another one. A missing / several keys = unread (null).
        const absKeys = tj && tj.abstractNum && typeof tj.abstractNum === 'object' ? Object.keys(tj.abstractNum) : [];
        numAbstract = absKeys.length === 1 ? String(absKeys[0]) : null;
        const ownLvl = Number.isInteger(numbering.level) ? numbering.level : 0;
        const lvlObj = abs && Array.isArray(abs.lvl) ? abs.lvl[ownLvl] : null;
        if (lvlObj && typeof lvlObj === 'object') {
          const f = {};
          if (lvlObj.numFmt && typeof lvlObj.numFmt === 'object' && lvlObj.numFmt.val !== undefined) f.numFmt = String(lvlObj.numFmt.val);
          if (typeof lvlObj.lvlText === 'string') f.lvlText = lvlObj.lvlText;
          if (typeof lvlObj.suff === 'string') f.suff = lvlObj.suff;
          if (typeof lvlObj.lvlJc === 'string') f.lvlJc = lvlObj.lvlJc;
          // W07-7 probe (evidence docx-w07-7-start1-20261007.json): ToJSON represents start=1 by
          // OMITTING the key -- measured in BOTH directions (a level explicitly moved 5 -> 1 loses
          // the key; a level NEVER set and a level explicitly set to 1 are IDENTICAL, key-absent,
          // and the saved file agrees: w:start=1 in every one of those cases). Absence is therefore
          // read as 1 -- but ONLY for this one key; a present, non-integer start stays unread, and
          // every OTHER missing field (numFmt/lvlText/suff/lvlJc) still means "unread".
          if (Number.isInteger(lvlObj.start)) f.start = lvlObj.start;
          else if (!('start' in lvlObj)) f.start = 1;
          // GH #319 (LIVE-measured, gh319-bulletcolorfont-probe-20261028): the glyph's OWN colour/
          // font live on this SAME level's rPr -- a plain object: color is {auto, r, g, b}, rFonts
          // is {ascii, ...} -- never the paragraph run's. hx2OwnColor mirrors the border-side
          // reader's own hx2 shape (docx-driver.cjs's borderSideFormat, line ~572) -- '#RRGGBB', or
          // 'auto' when the DS reports an auto-equivalent colour (auto === true), kept LOCAL (not
          // shared) since the two readers see DIFFERENT raw shapes (this one direct ToJSON ints,
          // that one an already-normalized side object) and a shared helper would hide that
          // difference, not simplify it.
          const rPr = lvlObj.rPr && typeof lvlObj.rPr === 'object' ? lvlObj.rPr : null;
          if (rPr) {
            const hx2OwnColor = n => Number(n).toString(16).padStart(2, '0').toUpperCase();
            const rc = rPr.color && typeof rPr.color === 'object' ? rPr.color : null;
            const color = rc && Number.isInteger(rc.r) && Number.isInteger(rc.g) && Number.isInteger(rc.b)
              ? '#' + hx2OwnColor(rc.r) + hx2OwnColor(rc.g) + hx2OwnColor(rc.b)
              : (rc && rc.auto === true ? 'auto' : null);
            if (color) f.color = color;
            const fonts = rPr.rFonts && typeof rPr.rFonts === 'object' ? rPr.rFonts : null;
            if (fonts && typeof fonts.ascii === 'string') f.font = fonts.ascii;
          }
          numFormat = f;
        }
      } catch (_) { numFormat = null; }
    }
` : ''}    // Wave 3 (rich-inline + notes), needle-free, measured live 2026-09-24 (rich probes 1-3):
    // a hyperlink is a child of ClassType 'hyperlink' (url, screen tip, displayed text, effective
    // format of its range); a note reference is an empty run whose DIRECT style is 'footnote
    // reference' / 'endnote reference'. The GetText above excludes both markers.
    const hyperlinks = [];
    const noteRefs = { footnote: 0, endnote: 0 };
    let childFailure = null;   // ONE child that cannot be read names itself for THIS paragraph; it never aborts the other paragraphs
    for (let j = 0; j < k; j += 1) {
      try {
        const child = el.GetElement(j);
        const cls = child && typeof child.GetClassType === 'function' ? child.GetClassType() : null;
        if (cls === 'hyperlink') {
          // GH #378 U2b-2: a footnote/endnote-reference run can sit INSIDE a hyperlink (nested, not
          // a sibling) -- the SAME DIRECT-style classification below applies to the hyperlink's OWN
          // children too, or a ref that survives a remove_link unwrap (the run moves back out as a
          // sibling) reads as a false mismatch (0 while nested, 1 after unwrap) to every consumer
          // that compares this count before/after (rich.cjs's add_link L3, families/hyperlink-remove.cjs).
          // A throw here is caught by the SAME outer try below, naming this whole child j -- never a
          // silent undercount (the per-element guard's own discipline, docx-rich-read-noterefs-named-vm).
          // rev6d (GH #378): the SAME walk also decides THIS hyperlink's own
          // containsNoteRef -- families/hyperlink-remove.cjs's classify() needs to attribute a
          // nested note-reference to the SPECIFIC link that carries it (the paragraph-level
          // noteRefs count alone cannot, when a paragraph holds more than one hyperlink).
          let linkHasNoteRef = false;
          if (typeof child.GetElementsCount === 'function' && typeof child.GetElement === 'function') {
            const hk = child.GetElementsCount();
            for (let hj = 0; hj < hk; hj += 1) {
              const hchild = child.GetElement(hj);
              const hcls = hchild && typeof hchild.GetClassType === 'function' ? hchild.GetClassType() : null;
              if (hcls === 'run' && typeof hchild.GetTextPr === 'function') {
                const hdp = hchild.GetTextPr();
                const hst = hdp && typeof hdp.GetStyle === 'function' ? hdp.GetStyle() : null;
                const hsn = hst && typeof hst.GetName === 'function' ? String(hst.GetName()) : '';
                if (hsn === 'footnote reference') { noteRefs.footnote += 1; linkHasNoteRef = true; }
                if (hsn === 'endnote reference') { noteRefs.endnote += 1; linkHasNoteRef = true; }
              }
            }
          }
          hyperlinks.push({ url: named('GetLinkedText', () => String(child.GetLinkedText() || '')), tip: named('GetScreenTipText', () => String(child.GetScreenTipText() || '')), text: named('GetDisplayedText', () => String(child.GetDisplayedText() || '')),
            style: named('GetRange/GetTextPr/GetStyle', () => { const hr = typeof child.GetRange === 'function' ? child.GetRange() : null; const hp = hr && typeof hr.GetTextPr === 'function' ? hr.GetTextPr() : null; const style = hp && typeof hp.GetStyle === 'function' ? hp.GetStyle() : null; return style && typeof style.GetName === 'function' ? String(style.GetName()) : null; }),
            containsNoteRef: linkHasNoteRef });
        }
        if (cls === 'run' && typeof child.GetTextPr === 'function') {
          const dp = child.GetTextPr();
          const st = dp && typeof dp.GetStyle === 'function' ? dp.GetStyle() : null;
          const sn = st && typeof st.GetName === 'function' ? String(st.GetName()) : '';
          if (sn === 'footnote reference') noteRefs.footnote += 1;
          if (sn === 'endnote reference') noteRefs.endnote += 1;
        }
      } catch (e) { if (childFailure === null) childFailure = 'UNOBSERVABLE:child ' + j + ': ' + String((e && e.message) || e).slice(0, 80); }
    }
    // GH #486 U2a (source-read from #486 U1-U1g's own LIVE engine probes -- NOT yet
    // LIVE-confirmed through THIS driver read itself): a HYPERLINK-type field (w:fldSimple/
    // w:fldChar) is never a 'hyperlink'-classed child at all -- the loop above structurally cannot
    // see it, and hyperlink-remove.cjs's classify() needs one resolvable pre-dispatch, the SAME way
    // the hyperlinks array above lets it resolve an ordinary <w:hyperlink>. Resolved by the field
    // instruction's OWN content (ToString() starts with "HYPERLINK") -- never
    // window.AscWord.fieldtype_HYPERLINK (measured NOT a number in a callCommand context) and
    // never instanceof CFieldInstructionHYPERLINK (the SAME class of global-reachability gap).
    // Paragraph.prototype.GetAllFields(false, arr) is the engine's OWN field enumeration (pushes
    // BOTH a w:fldSimple's ParaField and a w:fldChar's CComplexField uniformly); each item's own
    // .GetInstruction() gives the FieldInstructionBase this reads. kind:'simple' when the
    // instruction carries no complex-field back-link (ParaField.prototype.GetInstruction() never
    // calls SetComplexField on the instruction it synthesizes -- the engine's own RemoveHyperlink
    // structurally cannot remove this shape, per #486 U1d's own LIVE-measured TypeError); kind:
    // 'complex' when it does (CComplexField.prototype.private_UpdateInstruction links itself via
    // SetComplexField when built) -- the write side needs this to route to the right removal
    // mechanism. text is the field CONTAINER's own displayed content, read the SAME way as any
    // other content item (ParaRun.prototype.GetText(oText) exists on the raw run objects the
    // container's own GetElement(i) returns, source-confirmed; this concatenation itself is NOT
    // the same call path any existing LIVE probe exercised, so a LIVE round must confirm it before
    // this array is relied on for matchText-style disambiguation). el.Paragraph is the
    // ApiParagraph's own public property to the raw internal Paragraph (its constructor:
    // this.Paragraph=Paragraph) -- never obtained through GetElement/GetClassType.
    const hyperlinkFields = [];
    let hyperlinkFieldsFailure = null;
    try {
      const rawPara = el.Paragraph;
      if (rawPara && typeof rawPara.GetAllFields === 'function') {
        const fieldItems = [];
        rawPara.GetAllFields(false, fieldItems);
        for (let fi = 0; fi < fieldItems.length; fi += 1) {
          const container = fieldItems[fi];
          let instr = null;
          try { instr = typeof container.GetInstruction === 'function' ? container.GetInstruction() : null; } catch (e) { instr = null; }
          if (!instr) continue;
          let code = null;
          try { code = typeof instr.ToString === 'function' ? instr.ToString() : null; } catch (e) { code = null; }
          if (typeof code !== 'string' || code.indexOf('HYPERLINK') !== 0) continue;
          let complexField = null;
          try { complexField = typeof instr.GetComplexField === 'function' ? instr.GetComplexField() : null; } catch (e) { complexField = null; }
          let fieldHasNoteRef = false;
          const fieldText = named('field-container-GetElement/GetText', () => {
            let out = '';
            const cnt = typeof container.GetElementsCount === 'function' ? container.GetElementsCount() : 0;
            for (let ci = 0; ci < cnt; ci += 1) {
              const el2 = container.GetElement(ci);
              if (el2 && typeof el2.GetText === 'function') out += String(el2.GetText({ Text: '' }) || '');
              // U2b: OOXML does not restrict a footnote/endnote
              // reference run to sitting only inside <w:hyperlink> -- it is content like any other
              // run, so it can equally sit inside a field's own content between fldChar
              // separate/end (or inside fldSimple). The field container's own children walk the
              // SAME DIRECT-style classification the ordinary-hyperlink loop above uses.
              const fcls = el2 && typeof el2.GetClassType === 'function' ? el2.GetClassType() : null;
              if (fcls === 'run' && typeof el2.GetTextPr === 'function') {
                const fdp = el2.GetTextPr();
                const fst = fdp && typeof fdp.GetStyle === 'function' ? fdp.GetStyle() : null;
                const fsn = fst && typeof fst.GetName === 'function' ? String(fst.GetName()) : '';
                if (fsn === 'footnote reference' || fsn === 'endnote reference') fieldHasNoteRef = true;
              }
            }
            return out;
          });
          hyperlinkFields.push({ text: fieldText, kind: complexField ? 'complex' : 'simple', instructionCode: code, containsNoteRef: fieldHasNoteRef });
        }
      }
    } catch (e) { hyperlinkFieldsFailure = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    // GH #313 R2: this paragraph's own section index (value-based chain-walk, see sectionIndexOf
    // above) -- one call, el.GetSection(), its result used immediately, never stored and compared
    // against a separately-obtained section object.
    let sectionIndex;
    try { sectionIndex = typeof el.GetSection === 'function' ? sectionIndexOf(el.GetSection()) : 'UNOBSERVABLE:no-such-getter'; } catch (e) { sectionIndex = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    // GH #422 S1: the body-paragraph read gains the SAME inline type-tag array / field summary
    // header/footer paragraphs already carry. PLAIN_PARAGRAPH_TYPES/inlineTypesOf/fieldSummaryOf
    // are declared ABOVE the per-paragraph loop (own repro via vm, 2026-11-10, TWO distinct bugs
    // on the way here): first a temporal-dead-zone ReferenceError (the consts were declared AFTER
    // this call site, caught by inlineTypesOf's own try/catch into ['UNREAD']); then, after moving
    // them earlier but still INSIDE the loop body, a scoping bug readCell's own pre-existing
    // inlineTypesOf(e) call (table-cell read, below) exposed: a function declared inside a block
    // relies on Annex-B legacy hoisting here (this script carries no 'use strict' of its own) --
    // that binding is only created when the FunctionDeclaration statement itself EXECUTES, which
    // never happens if the loop's very first paragraph-only-filter skips every iteration via continue
    // (a document whose only top-level element is a TABLE, zero body paragraphs). The declarations
    // now sit BEFORE the loop entirely, at the same top level readCell/tblFormatOf already use, so
    // neither bug can recur. GH #397's own LIVE evidence showed inline: null here because this call
    // was missing entirely, not because the engine itself lacks the data
    // (docs/evidence/gh397-toc-fields-20261110, read via the product).
    // GH #422 v16 (the review's own LIVE finding, a large doc with a footnote-reference
    // paragraph: the SAME paragraph shape reads ['footnoteRef'] on a normal doc and ['UNREAD']
    // on the large one -- size- or state-dependent, cause unknown). This is the ONE call site
    // whose inline value read_text/read_formatting actually expose (attachTo()'s own h.inline,
    // inventory.cjs) -- the diagnostic side-channel is surfaced ONLY here, not at inlineTypesOf's
    // other call sites (readCell's table-cell paras, the table-cell Set-union, the drawing check),
    // so none of THEIR output gains a field nothing downstream of them expects.
    const inlineDiag = {};
    let inline = inlineTypesOf(el, inlineDiag);
    // GH #422 v17 (the review decision's own U-K3 finding + correction on a large-doc footnote-reference paragraph,
    // the review's own LIVE measurement): the throw this large-doc shape produces happens INSIDE
    // e.ToJSON(false, false) itself, atomically, for the WHOLE paragraph -- inlineTypesOf's own
    // walk() never runs at all in that case (it only ever traverses an ALREADY-parsed JSON object
    // and makes no further engine calls of its own, so there is no per-nested-element point inside
    // walk() to harden against a null-Id throw; the engine's native serializer either returns a
    // full JSON string or it does not). The ONLY independent, non-ToJSON signal this paragraph's
    // own footnote/endnote reference is readable at all comes from the LIGHT path already computed
    // above (noteRefs, from GetTextPr/GetStyle/GetName -- measured clean on this exact paragraph
    // shape by the card's own U-K2 v2 probe, before AND after a rewrite elsewhere in the document).
    // When the heavy path fails for this specific, well-understood reason, fall back to that light-
    // path signal instead of reporting a bare ['UNREAD'] that reads, to a preservation comparator,
    // as the paragraph's ENTIRE inline content having vanished -- inlineUnreadable (below) still
    // names that the heavy path degraded, so no information is silently hidden, only recovered
    // where a reliable independent source exists.
    if (inlineDiag.stage === 'TOJSON' && (noteRefs.footnote > 0 || noteRefs.endnote > 0)) {
      const fallback = [];
      if (noteRefs.footnote > 0) fallback.push('footnoteRef');
      if (noteRefs.endnote > 0) fallback.push('endnoteRef');
      inline = fallback.sort();
    }
    const fieldsDiag = {};
    const fields = fieldSummaryOf(el, fieldsDiag);
    const runInfo = { runs, nonRunChildren, runsCoverText: runs.map(r => r.text).join('') === text, hyperlinks: childFailure !== null ? childFailure : hyperlinks, noteRefs: childFailure !== null ? childFailure : noteRefs, hyperlinkFields: hyperlinkFieldsFailure !== null ? hyperlinkFieldsFailure : hyperlinkFields, sectionIndex, engineInternalId, inline, ...(inlineDiag.stage ? { inlineUnreadable: inlineDiag.stage + ':' + inlineDiag.detail } : {}), fields, ...(fieldsDiag.stage ? { fieldsUnreadable: fieldsDiag.stage + ':' + fieldsDiag.detail } : {}), ...(numbering ? { numbering${numberingFormat ? ': numbering.present === true ? { ...numbering, format: numFormat, abstractId: numAbstract } : numbering' : ''} } : {}), ...(numberingUnreadable ? { numberingUnreadable } : {}) };
    // The lookup is its own failure domain (gbolv2/gbolv3 LIVE): doc.Search THROWS "this.Content[nPos].ConvertParaContentPosToRangePos is not a
    // function" while converting a hit INSIDE a paragraph whose hyperlink holds a bookmark (S3: bookmark inside the link text, S5: exactly on the
    // link range -- the stored file carries the link and the bookmark in both). It is a throw, not a non-unique hit. ONLY that paragraph is
    // affected; every other paragraph and the bookmark list stay readable. For that paragraph the SAME common text properties are read from the
    // paragraph's own range (p.GetRange().GetTextPr(), the call the table-cell paragraph reads already use) -- NO Search; if that fails too, the
    // paragraph names the Search throw as before. A value read this way carries propsVia: 'paragraph-range'.
    let hits;
    let searchError = null;
    let p = null;
    let propsVia = null;
    try { hits = (doc.Search(text, { MatchCase: true }) || []).filter(r => String(r.GetText(textOpts) || '') === text); } catch (e) { searchError = String((e && e.message) || e).slice(0, 120); }
    if (searchError !== null) {
      try { const pr0 = typeof el.GetRange === 'function' ? el.GetRange() : null; p = pr0 && typeof pr0.GetTextPr === 'function' ? pr0.GetTextPr() : null; } catch (_) { p = null; }
      if (!p) { searchFailures.push({ index: i, error: searchError }); out.push({ text, props: null, searchUnobservable: 'UNOBSERVABLE:search-throws: ' + searchError, ...runInfo }); continue; }
      propsVia = 'paragraph-range';
    } else {
      // GH #312 / #311: several hits (the text also occurs inside ANOTHER paragraph) or none (a tab in the text, which
      // doc.Search never matches) are not an ambiguity for THIS paragraph: its properties are read from its own text
      // range, without the paragraph mark (GetRange() alone also reads the mark; docs/evidence/gh311-312-paragraph-lookup-probe-20261027.json).
      // GetRange(0, length) is NOT that range on every paragraph (measured LIVE, docs/evidence/link-paragraph-props-read-probe-20261030.json):
      // a hyperlink takes two range positions GetText does not count, and a reopened two-run paragraph read one character short too --
      // the paragraph's last characters were missed and a mixed paragraph read as bold. So the end is not assumed: the SMALLEST
      // GetRange(0, length + d) whose text IS the paragraph's text, d bounded by the element count; none -> props unread.
      if (hits.length !== 1) {
        try {
          const n = typeof el.GetElementsCount === 'function' ? el.GetElementsCount() : 0;
          let pr1 = null;
          for (let d = 0; d <= 2 * n + 2 && !pr1 && typeof el.GetRange === 'function'; d += 1) {
            try { const c = el.GetRange(0, text.length + d); if (c && String(c.GetText(textOpts) || '') === text) pr1 = c; } catch (_) {}
          }
          p = pr1 && typeof pr1.GetTextPr === 'function' ? pr1.GetTextPr() : null;
        } catch (_) { p = null; }
        if (p) { propsVia = 'paragraph-text-range'; } else {
          // GH #422 (LIVE-measured finding): a complex field's own marker characters
          // (fldChar begin/instrText/separate/end) occupy coordinate positions
          // the widening loop above counts against its d <= 2*n+2 budget, but they never show up
          // in GetText() -- so on a complex-field paragraph the loop can spend its whole budget and
          // still never find a window whose text equals the paragraph's own text. LAST RESORT ONLY,
          // never a replacement for the loop above: RED CONTROL 2 (gh312-docx-substring-paragraph-
          // props-read-vm.test.cjs) proves the WHOLE range (GetRange() with no arguments) also reads
          // the paragraph MARK's own formatting, which can differ from the text's -- a real loss of
          // precision this path accepts only because the loop above already gave up, and the
          // alternative is props: null either way.
          try {
            const whole = typeof el.GetRange === 'function' ? el.GetRange() : null;
            p = whole && typeof whole.GetTextPr === 'function' ? whole.GetTextPr() : null;
          } catch (_) { p = null; }
          if (p) propsVia = 'paragraph-whole-range-fallback';
        }
        if (!p) { out.push({ text, props: null, ...runInfo }); continue; }
      } else p = hits[0].GetTextPr();
      if (!p) { out.push({ text, props: null, ...runInfo }); continue; }
    }
    const get = ((hits && hits.length === 1) || propsVia === 'paragraph-text-range') ? runTextPrReader(p) : (m => (typeof p[m] === 'function' ? p[m]() : undefined));
    // GH #416 U6b: the paragraph-level props read above takes the SAME one-ToJSON path as the run loop (runTextPrReader, GH #416 U3c) -- but ONLY on the two branches LIVE-proven equal (U6, 17469/17469 + 228/228 compared
    // pairs, 0 differing, on a formatting-rich fixture with inherited formatting): the single Search hit's TextPr and the smallest GetRange(0, length + d) whose text is the paragraph text. The two other branches
    // (the whole-paragraph-range fallback and the Search-threw paragraph range) were NOT walked by that measurement (0 visits): they STAY on the getters, unchanged.
    const props = { bold: get('GetBold'), italic: get('GetItalic'), underline: get('GetUnderline'),
      strike: get('GetStrikeout'), fontFamily: get('GetFontFamily'), fontSize: get('GetFontSize'), language: get('GetLanguage'),
      color: colorHex(get('GetColor')), highlight: get('GetHighlight'), vertAlign: get('GetVertAlign'),
      // GH #318: LIVE-MEASURED -- GetSpacing() == written-points*20 across {-2,0,1,3,6}pt, negative
      // included. Twips, same convention as every other point<->twip boundary in this family.
      characterSpacing: get('GetSpacing') };
    // Whole-paragraph formatting, normalized as the source's direct read does
    // (docx-session-formatting.cjs readSemanticFormatting): booleans, font size in points,
    // alignment name, spacing in points, line spacing, style name, language.
    const format = {};
    for (const k of ['bold', 'italic', 'underline', 'strike']) if (props[k] !== undefined) format[k] = !!props[k];
    if (props.fontFamily) format.fontFamily = String(props.fontFamily);
    if (Number.isFinite(Number(props.fontSize))) { const n = Number(props.fontSize); format.fontSize = n / 2; }
    if (props.language) format.language = String(props.language);
    if (props.color) format.color = props.color;
    if (props.highlight) format.highlight = String(props.highlight);
    if (props.vertAlign) format.vertAlign = String(props.vertAlign);
    if (Number.isFinite(Number(props.characterSpacing))) { const n = Number(props.characterSpacing); format.characterSpacing = n / 20; }
    if (typeof el.GetStyle === 'function') { const st = el.GetStyle(); if (st && typeof st.GetName === 'function' && st.GetName()) format.style = String(st.GetName()); }
    const pp = typeof el.GetParaPr === 'function' ? el.GetParaPr() : null;
    if (pp) {
      if (typeof pp.GetJc === 'function') {
        const v = pp.GetJc();
        if (typeof v === 'string' && ['left', 'right', 'center', 'justify'].includes(v.toLowerCase())) format.alignment = v.toLowerCase();
        else { const jc = { 0: 'right', 1: 'left', 2: 'center', 3: 'justify' }; if (Object.prototype.hasOwnProperty.call(jc, v)) format.alignment = jc[v]; }
      }
      if (typeof pp.GetSpacingBefore === 'function') { const v = Number(pp.GetSpacingBefore()); if (Number.isFinite(v)) format.spaceBefore = v / 20; }
      if (typeof pp.GetSpacingAfter === 'function') { const v = Number(pp.GetSpacingAfter()); if (Number.isFinite(v)) format.spaceAfter = v / 20; }
      // GH #231b (docs/GH231-FORMAT-TEXT-PARAGRAPH-PROPS-DECISION.md section 8): the ORIGINAL formula here
      // (ported offline from the source oracle, 5d9caa1d, never independently LIVE-verified by this team)
      // was n>10 ? (n>=200 ? n/240 : (n+1)/100) : n -- NOT a clean inverse of this family's own write,
      // SetSpacingLine(wanted.lineSpacing * 240, 'auto') (formatting.cjs:543/623): for any written multiplier
      // below 200/240≈0.833 the old formula read back a WRONG value (write 0.5 -> old formula gives 1.21).
      // Every write in THIS codebase always uses the 'auto' rule, whose OOXML unit is UNCONDITIONALLY
      // 240ths-of-a-line (ECMA-376 w:spacing/@w:line under lineRule='auto') -- so the single, uniform
      // inverse n/240 is the correct conversion for every value this family can ever write. The
      // n>=200/(n+1)/100 branch is PENDING LIVE CONFIRMATION to have been a genuine bug (not a real,
      // alternate OOXML convention this family also produces) -- test/live/gh231b-linespacing-read-roundtrip-probe.live.cjs
      // (not run by this agent) measures the RAW GetSpacingLineValue()/GetSpacingLineRule() returns across
      // a value grid to settle this before the fix lands LIVE.
      // GH #315: LIVE-MEASURED. GetSpacingLineRule() EXISTS and returns exactly 'exact'/'atLeast' as
      // written, across all 10 tested (value, rule) pairs; GetLineRule and GetSpacingLine are
      // missing-method (the other two gh231b's own probe tried). GetSpacingLineValue() ==
      // written-points*20 for every one of the 10.
      const ruleGetter = typeof pp.GetSpacingLineRule === 'function' ? pp.GetSpacingLineRule() : undefined;
      if (typeof pp.GetSpacingLineValue === 'function') {
        const n = Number(pp.GetSpacingLineValue());
        if (Number.isFinite(n)) {
          if (ruleGetter === 'exact' || ruleGetter === 'atLeast') { format.lineSpacingRule = ruleGetter; format.lineHeight = n / 20; }
          else {
            format.lineSpacing = n / 240;
            // GH #315: lineSpacingRule itself is an observable SENTINEL whenever this read runs
            // at all (mirrors shading's 'auto' sentinel, docx-driver.cjs's own established
            // pattern) -- compare()'s pairing-aware lineHeight branch needs it present even when
            // the rule-getter never found anything but 'auto'/undefined, so a request for
            // exact/atLeast on a never-touched paragraph is a provable MISMATCH (-> APPLY), not
            // an unobservable fail-closed.
            format.lineSpacingRule = 'auto';
          }
        }
      }
      // W-09 (indentation + shading): same points-externally/twips-internally convention as
      // spaceBefore/spaceAfter above (measured: SetIndLeft(720) round-trips as 720 in the saved
      // <w:ind>, i.e. the Builder's own unit is already twips). GetIndFirstLine() reports the
      // signed value as set, even when the file stores a negative first-line as <w:hanging> --
      // no sign handling needed here.
      if (typeof pp.GetIndLeft === 'function') { const v = Number(pp.GetIndLeft()); if (Number.isFinite(v)) format.indentLeft = v / 20; }
      if (typeof pp.GetIndRight === 'function') { const v = Number(pp.GetIndRight()); if (Number.isFinite(v)) format.indentRight = v / 20; }
      if (typeof pp.GetIndFirstLine === 'function') { const v = Number(pp.GetIndFirstLine()); if (Number.isFinite(v)) format.indentFirstLine = v / 20; }
      // shading as a 6-digit hex string, 'auto' when none is set -- an ABSENT key would be
      // unobservable (compare() treats undefined like null) and fail-close every first request.
      // a maintainer review: MEASURED shapes -- an untouched paragraph's GetShd() is null (W-09 matrix,
      // control), a set one an ApiColor whose GetRGB() is an {r,g,b} OBJECT and GetHex() '#RRGGBB'
      // (W-08 shape probe). null / IsAutoColor() -> 'auto'; else GetHex(); anything else stays unread.
      if (typeof pp.GetShd === 'function') {
        const shd = pp.GetShd();
        if (shd === null) format.shading = 'auto';
        else if (shd && typeof shd.IsAutoColor === 'function' && shd.IsAutoColor()) format.shading = 'auto';
        else if (shd && typeof shd.GetHex === 'function') {
          const h = String(shd.GetHex() || '').replace('#', '');
          if (/^[0-9a-fA-F]{6}$/.test(h)) format.shading = h.toUpperCase();
        }
      }
      // W-09 tabs / per-side border / pagination flags (W09-1a
      // through 1e): NO Get-counterpart exists for ANY of these (MEASURED, not merely unread) --
      // ParaPr.ToJSON() is the ONLY reader. An ABSENT key is a DEFINITE state here (OOXML's own
      // presence-only semantics: no w:tabs/w:pBdr/w:keepNext element means none/off), never
      // UNOBSERVABLE -- UNLIKE style-definition.cjs's 'inherited' convention, which exists
      // because a STYLE inherits from a base style; a plain document PARAGRAPH does not.
      // Units: tabs pos and border size round-trip UNCHANGED through the raw ToJSON value
      // (W09-1b/1c: SetTabs pos 720 -> saved w:pos=720 -> ToJSON pos 720; Set*Border sz 8 ->
      // saved w:sz=8 -> ToJSON sz 8), confirming TWIPS for pos and EIGHTHS-OF-A-POINT for sz --
      // divided back to points here (/20, /8), the SAME externally-points convention every other
      // paragraph measurement in this file already uses.
      if (typeof pp.ToJSON === 'function') {
        let ptj = null;
        try {
          const rawPp = pp.ToJSON();
          ptj = typeof rawPp === 'string' ? JSON.parse(rawPp) : rawPp;
        } catch (_) { ptj = null; }
        if (ptj && typeof ptj === 'object') {
          format.tabs = Array.isArray(ptj.tabs)
            ? ptj.tabs.map(t => ({ pos: Number.isFinite(Number(t && t.pos)) ? Number(t.pos) / 20 : null, align: t && typeof t.val === 'string' ? t.val : null }))
            : [];
          const pBdr = ptj.pBdr && typeof ptj.pBdr === 'object' ? ptj.pBdr : {};
          const hx2 = n => Number(n).toString(16).padStart(2, '0').toUpperCase();
          const borderSideFormat = side => {
            if (!side || typeof side !== 'object') return null;
            const c = side.color && typeof side.color === 'object' ? side.color : null;
            const color = c && Number.isInteger(c.r) && Number.isInteger(c.g) && Number.isInteger(c.b) ? hx2(c.r) + hx2(c.g) + hx2(c.b) : (c && c.auto === true ? 'auto' : null);
            // GH #314 (LIVE-measured): space round-trips through ToJSON as
            // a PLAIN POINTS value (no /8 factor like sz -- confirmed: the SAME number the DS
            // itself stored in the w:space attribute, not a further-scaled one). The value may
            // already be the DS's own lossy rounding of whatever was written (mm-then-point); this
            // read does not re-derive or correct it, only passes through what ToJSON reports.
            return {
              style: typeof side.value === 'string' ? side.value : null,
              size: Number.isFinite(Number(side.sz)) ? Number(side.sz) / 8 : null,
              color,
              space: Number.isFinite(Number(side.space)) ? Number(side.space) : null,
            };
          };
          format.borderTop = borderSideFormat(pBdr.top);
          format.borderBottom = borderSideFormat(pBdr.bottom);
          format.borderLeft = borderSideFormat(pBdr.left);
          format.borderRight = borderSideFormat(pBdr.right);
          format.keepNext = ptj.keepNext === true;
          format.keepLines = ptj.keepLines === true;
          format.pageBreakBefore = ptj.pageBreakBefore === true;
          format.widowControl = ptj.widowControl === true;
          // GH #290 (docs/evidence/gh290-paragraph-format-public-api-20261021.json): the boolean keys above are the DIRECT
          // value with an absent flag read as false -- but a paragraph DOES inherit these from its style (Heading 1 keepNext /
          // keepLines, measured). paginationDirect keeps the distinction: true | false (explicit w:val) | null (absent).
          const dflag = v => (typeof v === 'boolean' ? v : null);
          format.paginationDirect = { keepNext: dflag(ptj.keepNext), keepLines: dflag(ptj.keepLines), pageBreakBefore: dflag(ptj.pageBreakBefore), widowControl: dflag(ptj.widowControl) };
        }
      }
    }
    out.push({ text, props, format, ...(propsVia ? { propsVia } : {}), ...runInfo });
  }
${sl && sl.part === 'paragraphs' ? '  return { paragraphs: out, searchFailures, next: __next, fp: __fp() };\n' : ''}  // Wave 3, document level: bookmarks (name + the text of its range), the first paragraph of every
  // footnote/endnote, and whether the editor's cursor is in the MAIN body (GetCurrentFootEndnote()
  // null) -- after a note write it is not, until the note command restores it (rich probes 2-3).
  // Each field is read on its own; an unreadable one is absent (unknown), never an empty list.
  const docInfo = {};
  // GH #479 U2 v6 (a LIVE-measured finding + GO on the card's own comment thread): the SAME
  // engine-native internal id (ApiParagraph.GetInternalId(), GH #469's own comment above) plus
  // classType, captured for EVERY top-level element here, by POSITION ("index", a FRESH
  // doc.GetElement(i) walk -- never reusing the per-paragraph loop above, which for a sliced
  // 'paragraphs'-part read already returned early without reaching this point at all, and for a
  // sliced 'document'-part read iterates ZERO times by construction (its own range starts at
  // n), so it could never have produced the FULL list this field needs regardless). This is
  // GH #271's own "merged sliced read equals the single-call read" invariant, honoured by never
  // depending on the OTHER slice's own loop range -- this field is complete whenever it is
  // present at all (non-sliced, or the 'document' part of a sliced read), absent only on a
  // sliced 'paragraphs'-part read, which returns before this line. inventory.cjs's attachTo()
  // attaches each HTML-projected block's own engineInternalId by a TEXT match against this
  // file's per-paragraph array -- which can leave it null when a paragraph's own text does not
  // match that array's text uniquely (measured case: a track-mode pending-deletion paragraph).
  // This positional list lets locateChangeBlockByReviewedElement (inventory.cjs) fall back to
  // POSITION instead, under its OWN, separately named guards (length/kind/classType) -- never
  // assumed safe here; this is a read-only CAPTURE, nothing downstream of this file is changed
  // by its mere presence. Read the SAME defensive, never-throwing way every other possibly-
  // absent getter in this file already is: 'UNOBSERVABLE:no-such-getter' / null on absence,
  // 'UNOBSERVABLE:<message>' on a throw -- never a guessed value.
  const topLevelIds = [];
  for (let ti = 0; ti < n; ti += 1) {
    const tel = doc.GetElement(ti);
    let tid;
    try { tid = tel && typeof tel.GetInternalId === 'function' ? String(tel.GetInternalId()) : 'UNOBSERVABLE:no-such-getter'; } catch (e) { tid = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    let tcls;
    try { tcls = tel && typeof tel.GetClassType === 'function' ? tel.GetClassType() : null; } catch (e) { tcls = null; }
    topLevelIds.push({ index: ti, id: tid, classType: tcls });
  }
  docInfo.topLevelIds = topLevelIds;
  // GH #479 U10 (a LIVE finding): a pending change inside a table cell names the CELL paragraph as its reviewed element, and a cell paragraph is not a
  // top-level element, so topLevelIds can never place it. The ids of the paragraphs of every TOP-LEVEL table's cells are captured here, by table ordinal /
  // row / column (the same ordinal the inventory's table blocks follow), so the locator can place such a change in its table by id. A nested table inside a
  // cell is not walked (its changes stay unplaced, named). Read defensively: a failed walk leaves the field ABSENT (unread), never an empty list.
  try {
    const cellIds = [];
    let tableOrdinal = 0;
    let overflow = false;
    for (let ti = 0; ti < n && !overflow; ti += 1) {
      const tel = doc.GetElement(ti);
      let tcls = null;
      try { tcls = tel && typeof tel.GetClassType === 'function' ? tel.GetClassType() : null; } catch (e) { tcls = null; }
      if (tcls !== 'table') continue;
      const rowCount = tel.GetRowsCount();
      for (let r = 0; r < rowCount && !overflow; r += 1) {
        const row = tel.GetRow(r);
        const cellCount = row.GetCellsCount();
        for (let c = 0; c < cellCount && !overflow; c += 1) {
          const content = row.GetCell(c).GetContent();
          const k = content.GetElementsCount();
          for (let j = 0; j < k; j += 1) {
            const pel = content.GetElement(j);
            let pid = null;
            try { pid = pel && typeof pel.GetInternalId === 'function' ? String(pel.GetInternalId()) : null; } catch (e) { pid = null; }
            if (pid !== null) cellIds.push({ tableIndex: tableOrdinal, row: r, col: c, id: pid });
            if (cellIds.length > 5000) { overflow = true; break; }
          }
        }
      }
      tableOrdinal += 1;
    }
    if (!overflow) docInfo.tableCellIds = cellIds;
  } catch (e) { /* unread: the field stays absent */ }
  // GH #479 U10 v12: a pending change inside a DRAWING's text (a shape text box) names the shape's own paragraph as its reviewed element -- neither a top-level
  // element nor a table cell. The ids of the paragraphs inside every top-level paragraph's SHAPE text are captured here, by the host paragraph's top-level
  // index, so the locator can place such a change on its host paragraph by id. Only a 'shape' drawing carries text content: an image / chart is skipped (it
  // has none), a shape whose content cannot be read leaves the whole field ABSENT (unread), never a partial list.
  try {
    const drawingIds = [];
    let overflow = false;
    for (let ti = 0; ti < n && !overflow; ti += 1) {
      const hel = doc.GetElement(ti);
      let hcls = null;
      try { hcls = hel && typeof hel.GetClassType === 'function' ? hel.GetClassType() : null; } catch (e) { hcls = null; }
      if (hcls !== 'paragraph' || typeof hel.GetAllDrawingObjects !== 'function') continue;
      const objs = hel.GetAllDrawingObjects() || [];
      for (let k = 0; k < objs.length && !overflow; k += 1) {
        let dcls = null;
        try { dcls = objs[k].GetClassType(); } catch (e) { dcls = null; }
        if (dcls !== 'shape') continue;
        // READ-REWRITES-STORED U7: GetDocContent() on a shape with NO text body CREATES the body and dirties the editor (LIVE, prod DS, 2026-11-23). The shape's own ToJSON (not dirtying) names it:
        // only an explicit graphic.content === null skips the call (such a shape has no paragraph ids to list anyway); every other / unreadable value reads exactly as before.
        let __noBody = false;
        try { const __j = JSON.parse(objs[k].ToJSON(false, false)); const __g = __j && typeof __j === 'object' ? __j.graphic : null; __noBody = !!(__g && typeof __g === 'object' && Object.prototype.hasOwnProperty.call(__g, 'content') && __g.content === null); } catch (e) { __noBody = false; }
        if (__noBody) continue;
        const content = objs[k].GetDocContent();
        const cn = content ? content.GetElementsCount() : 0;
        for (let j = 0; j < cn; j += 1) {
          const pel = content.GetElement(j);
          let pid = null;
          try { pid = pel && typeof pel.GetInternalId === 'function' ? String(pel.GetInternalId()) : null; } catch (e) { pid = null; }
          if (pid !== null) drawingIds.push({ hostIndex: ti, id: pid });
          if (drawingIds.length > 5000) { overflow = true; break; }
        }
      }
    }
    if (!overflow) docInfo.drawingContentIds = drawingIds;
  } catch (e) { /* unread: the field stays absent */ }
  // GH #479 U10.11: a pending change in a header / footer part or inside a BLOCK content control (a table of contents is one) names a paragraph that is neither a top-level
  // element nor a table cell. The ids of every header / footer paragraph (by section / kind / variant) and of every block content control's paragraphs (by the control's
  // top-level index) are captured so the locator can place such a change by id. Read defensively and separately: a failed walk leaves its OWN field ABSENT (unread).
  try {
    const partIds = [];
    const secs = typeof doc.GetSections === 'function' ? (doc.GetSections() || []) : [];
    for (let si = 0; si < secs.length && partIds.length <= 5000; si += 1) {
      for (const kind of ['header', 'footer']) {
        for (const v of ['default', 'even', 'title']) {
          const part = kind === 'header' ? secs[si].GetHeader(v, false) : secs[si].GetFooter(v, false);
          if (!part) continue;
          const pn = part.GetElementsCount();
          for (let j = 0; j < pn; j += 1) {
            const pel = part.GetElement(j);
            let pid = null;
            try { pid = pel && typeof pel.GetInternalId === 'function' ? String(pel.GetInternalId()) : null; } catch (e) { pid = null; }
            let pcls = null;
            try { pcls = pel && typeof pel.GetClassType === 'function' ? String(pel.GetClassType()) : null; } catch (e) { pcls = null; }
            if (pid !== null) partIds.push({ part: kind, section: si, variant: v, id: pid, cls: pcls });
          }
        }
      }
    }
    if (partIds.length <= 5000) docInfo.partContentIds = partIds;
  } catch (e) { /* unread: the field stays absent */ }
  try {
    const sdtIds = [];
    for (let ti = 0; ti < n && sdtIds.length <= 5000; ti += 1) {
      const sel = doc.GetElement(ti);
      let scls = null;
      try { scls = sel && typeof sel.GetClassType === 'function' ? sel.GetClassType() : null; } catch (e) { scls = null; }
      if (scls !== 'blockLvlSdt' || typeof sel.GetContent !== 'function') continue;
      const sc = sel.GetContent();
      const sn = sc ? sc.GetElementsCount() : 0;
      for (let j = 0; j < sn; j += 1) {
        const pel = sc.GetElement(j);
        let pid = null;
        try { pid = pel && typeof pel.GetInternalId === 'function' ? String(pel.GetInternalId()) : null; } catch (e) { pid = null; }
        if (pid !== null) sdtIds.push({ hostIndex: ti, id: pid });
      }
    }
    if (sdtIds.length <= 5000) docInfo.sdtContentIds = sdtIds;
  } catch (e) { /* unread: the field stays absent */ }
  // GH #491 U2: the paragraphs INSIDE every BLOCK-level content control, with the control's own tag / alias / lock and the paragraph's own inline-type read (the SAME ToJSON-based inlineTypesOf the
  // top-level paragraph read uses -- GH #491 U1 LIVE: the paragraph's ToJSON discriminates a field paragraph from a plain one inside a block control, the element classes do not). The top-level
  // paragraph loop never enters a control's content, so these paragraphs had NO inline read and the rewrite refused them as field-state-unobservable. COMPLETE OR ABSENT: any throw, or more than
  // 5000 entries, leaves the whole field absent (unread). A paragraph whose own ToJSON cannot be read carries ['UNREAD'] and its diag stage (named, never silently field-free).
  try {
    const sdtParas = [];
    let sdtParasComplete = true;
    for (let ti = 0; ti < n && sdtParasComplete; ti += 1) {
      const sel = doc.GetElement(ti);
      let scls = null;
      try { scls = sel && typeof sel.GetClassType === 'function' ? sel.GetClassType() : null; } catch (e) { scls = null; }
      if (scls !== 'blockLvlSdt' || typeof sel.GetContent !== 'function') continue;
      const strOrNull = fn => { try { const v = typeof sel[fn] === 'function' ? sel[fn]() : null; return typeof v === 'string' ? v : null; } catch (e) { return null; } };
      const meta = { tag: strOrNull('GetTag'), alias: strOrNull('GetAlias'), lock: strOrNull('GetLock') };
      const sc = sel.GetContent();
      const sn = sc ? sc.GetElementsCount() : 0;
      for (let j = 0; j < sn; j += 1) {
        const pel = sc.GetElement(j);
        if (!pel || typeof pel.GetClassType !== 'function' || pel.GetClassType() !== 'paragraph') continue;
        const pdiag = {};
        const ptext = String(pel.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '');
        const pinline = inlineTypesOf(pel, pdiag);
        // the property baseline the rewrite preserves the run formatting FROM (the SAME getters the top-level read uses): the text properties of the paragraph's own text range -- the SMALLEST
        // GetRange(0, length + d) whose text IS the paragraph's text (the end is not assumed, the top-level fallback's own rule); none -> null (unread, named by the consumer)
        let sprops = null;
        try {
          const n2 = typeof pel.GetElementsCount === 'function' ? pel.GetElementsCount() : 0;
          let pr1 = null;
          for (let dd = 0; dd <= 2 * n2 + 2 && !pr1 && typeof pel.GetRange === 'function'; dd += 1) {
            try { const c2 = pel.GetRange(0, ptext.length + dd); if (c2 && String(c2.GetText(textOpts) || '') === ptext) pr1 = c2; } catch (e) { /* the next end */ }
          }
          const tp = pr1 && typeof pr1.GetTextPr === 'function' ? pr1.GetTextPr() : null;
          if (tp) {
            const g = function (m) { return typeof tp[m] === 'function' ? tp[m]() : undefined; };
            sprops = { bold: g('GetBold'), italic: g('GetItalic'), underline: g('GetUnderline'), strike: g('GetStrikeout'), fontFamily: g('GetFontFamily'), fontSize: g('GetFontSize'), language: g('GetLanguage'), color: colorHex(g('GetColor')), highlight: g('GetHighlight'), vertAlign: g('GetVertAlign'), characterSpacing: g('GetSpacing') };
          }
        } catch (e) { sprops = null; }
        sdtParas.push({ hostIndex: ti, index: j, tag: meta.tag, alias: meta.alias, lock: meta.lock, text: ptext, inline: pinline, props: sprops, inlineUnreadable: pdiag.stage ? pdiag.stage + (pdiag.detail ? ': ' + pdiag.detail : '') : null });
        if (sdtParas.length > 5000) { sdtParasComplete = false; break; }
      }
    }
    if (sdtParasComplete) docInfo.sdtParagraphs = sdtParas;
  } catch (e) { /* unread: the field stays absent */ }
  // GH #479 U10.10: a pending change inside a FOOTNOTE / ENDNOTE names one of the note's own paragraphs as its reviewed element. The id of every paragraph of every note (the first
  // paragraph and its GetNext() chain), by kind and index in the note list, is captured so the locator can place such a change by id. COMPLETE OR ABSENT: a chain that cannot be
  // walked to its end (a throwing GetNext, the guard bound) leaves the whole field ABSENT (unread) -- a partial id list would let an unread note paragraph look like "not in the note".
  try {
    const noteIds = [];
    let complete = true;
    for (const kind of ['footnote', 'endnote']) {
      const firsts = (kind === 'footnote' ? doc.GetFootnotesFirstParagraphs() : doc.GetEndNotesFirstParagraphs()) || [];
      for (let i = 0; i < firsts.length && complete; i += 1) {
        let p = firsts[i];
        let guard = 0;
        while (p && complete) {
          let pid = null;
          try { pid = typeof p.GetInternalId === 'function' ? String(p.GetInternalId()) : null; } catch (e) { pid = null; }
          if (pid === null) { complete = false; break; }
          noteIds.push({ kind, index: i, id: pid });
          if (noteIds.length > 5000 || guard >= 40) { complete = false; break; }
          let next = null;
          try { next = p.GetNext(); } catch (e) { complete = false; break; }
          p = next;
          guard += 1;
        }
      }
    }
    if (complete) docInfo.noteContentIds = noteIds;
  } catch (e) { /* unread: the field stays absent */ }
  const noteText = p => String(p.GetText(textOpts) || '').replace(/^\\s+|[\\r\\n]+$/g, '');
  // per bookmark: ONE bookmark whose range cannot be read names ITS OWN call in ITS text, the other bookmarks stay readable (the whole list is absent only if the NAMES cannot be listed)
  try { docInfo.bookmarks = (doc.GetAllBookmarksNames() || []).map(name => { const r = named('GetBookmarkRange', () => doc.GetBookmarkRange(name)); return { name: String(name), text: typeof r === 'string' ? r : (r ? named('GetText', () => String(r.GetText(textOpts) || '')) : null) }; }); } catch (_) { /* unread */ }
  try { docInfo.footnotes = (doc.GetFootnotesFirstParagraphs() || []).map(noteText); } catch (_) { /* unread */ }
  try { docInfo.endnotes = (doc.GetEndNotesFirstParagraphs() || []).map(noteText); } catch (_) { /* unread */ }
  // GH #226 3 (additive; the first-paragraph fields above are UNCHANGED for every old consumer): the FULL paragraph list of each note through the
  // PUBLIC GetNext() chain of its first paragraph (GH #226 2 LIVE: FULL on DS 9.3.5, read-only, no selection change). The chain is TRUSTED only when it
  // ends by GetNext() === null within NOTE_CHAIN_MAX steps and never reaches the first paragraph of ANOTHER note (a text match used ONLY as an overrun
  // DETECTOR that marks the note incomplete -- never as a boundary to cut at); anything else is NAMED: { paragraphs: the ones read, complete: false,
  // stop: 'no-getnext' | 'error' | 'overrun-suspected' | 'bound' }, never a guessed full text. A chain that is unreadable as a whole is absent (unknown).
  const NOTE_CHAIN_MAX = 40;
  const noteChains = firsts => {
    const firstTexts = firsts.map(noteText);
    return firsts.map((first, i) => {
      const paragraphs = [firstTexts[i]];
      if (!first || typeof first.GetNext !== 'function') return { paragraphs, complete: false, stop: 'no-getnext' };
      let p = first;
      for (let n = 0; n < NOTE_CHAIN_MAX; n += 1) {
        let next = null;
        try { next = p.GetNext(); } catch (_) { return { paragraphs, complete: false, stop: 'error' }; }
        if (!next) return { paragraphs, complete: true, stop: 'null' };
        const t = noteText(next);
        if (t !== '' && firstTexts.some((ft, j) => j !== i && ft === t)) return { paragraphs, complete: false, stop: 'overrun-suspected' };
        paragraphs.push(t);
        p = next;
      }
      return { paragraphs, complete: false, stop: 'bound' };
    });
  };
  try { docInfo.footnoteChains = noteChains(doc.GetFootnotesFirstParagraphs() || []); } catch (_) { /* unread */ }
  try { docInfo.endnoteChains = noteChains(doc.GetEndNotesFirstParagraphs() || []); } catch (_) { /* unread */ }
${includeComments ? `  // GH #269b (opt-in: only a read_comments request pays for it; READ-only -- no Set*/Add*/Delete/Push, no selection change): every top-level comment of the MAIN
  // document through the PUBLIC doc.GetAllComments(), per field in its own guard (a failed field is NAMED 'UNOBSERVABLE:<reason>', a missing getter likewise,
  // never a guessed value); the replies through GetRepliesCount()/GetReply(i). The range anchor has NO public getter (docs/GH269-DOCX-COMMENTS-READ-WRITE-RESEARCH.md
  // 2.) -- the quote is the text at CREATION time, not a live anchor. A header/footer/note comment is not enumerated (the main document's CommentsManager only).
  try {
    const unob = e => 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80);
    const pick = (o, k, f) => { try { o[k] = f(); } catch (e) { o[k] = unob(e); } };
    docInfo.comments = (doc.GetAllComments() || []).map(c => {
      const row = {};
      pick(row, 'id', () => c.GetId()); pick(row, 'text', () => c.GetText()); pick(row, 'author', () => c.GetAuthorName()); pick(row, 'userId', () => c.GetUserId());
      pick(row, 'timeUtc', () => c.GetTimeUTC()); pick(row, 'quote', () => c.GetQuoteText()); pick(row, 'solved', () => c.IsSolved());
      row.replies = [];
      try {
        const n = c.GetRepliesCount();
        for (let k = 0; k < n; k += 1) { const r = c.GetReply(k); const rr = {}; pick(rr, 'text', () => r.GetText()); pick(rr, 'author', () => r.GetAuthorName()); pick(rr, 'userId', () => r.GetUserId()); row.replies.push(rr); }
      } catch (e) { row.replies = unob(e); }
      return row;
    });
  } catch (_) { /* unread: GetAllComments is absent or threw -- the field stays absent (unknown), not an empty list */ }
` : ''}${includeCoreProperties ? `  // GH #429 (opt-in: only set_core_properties/read_core_properties pay for it): docProps/core.xml
  // through the PUBLIC doc.GetCore(), per field in its own guard (a failed/missing getter is NAMED
  // 'UNOBSERVABLE:<reason>', never a guessed value). lastModifiedBy/modified are NEVER read through
  // the getter here at all -- the U1 LIVE finding showed a fresh session's own GetLastModifiedBy/
  // GetModified answer the FIXTURE's original metadata, not this document's actual saved state (the
  // server stamps those two fields into the file at save/export time, and the editor's in-memory
  // model never re-reads them on open) -- so both are hardcoded to a NAMED 'UNOBSERVABLE:stamped-by-
  // server-at-save' marker, never the unreliable live value.
  try {
    const coreUnob = e => 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80);
    const core = typeof doc.GetCore === 'function' ? doc.GetCore() : null;
    if (core) {
      const pickCore = (k, f) => { try { return f(); } catch (e) { return coreUnob(e); } };
      docInfo.core = {
        title: typeof core.GetTitle === 'function' ? pickCore('title', () => core.GetTitle()) : 'UNOBSERVABLE:no-GetTitle',
        subject: typeof core.GetSubject === 'function' ? pickCore('subject', () => core.GetSubject()) : 'UNOBSERVABLE:no-GetSubject',
        keywords: typeof core.GetKeywords === 'function' ? pickCore('keywords', () => core.GetKeywords()) : 'UNOBSERVABLE:no-GetKeywords',
        creator: typeof core.GetCreator === 'function' ? pickCore('creator', () => core.GetCreator()) : 'UNOBSERVABLE:no-GetCreator',
        created: typeof core.GetCreated === 'function' ? pickCore('created', () => core.GetCreated()) : 'UNOBSERVABLE:no-GetCreated',
        lastModifiedBy: 'UNOBSERVABLE:stamped-by-server-at-save',
        modified: 'UNOBSERVABLE:stamped-by-server-at-save',
      };
    } else {
      docInfo.core = 'UNOBSERVABLE:no-GetCore';
    }
  } catch (_) { /* unread: the field stays absent (unknown) */ }
` : ''}  try { docInfo.inMainBody = doc.GetCurrentFootEndnote() === null; } catch (_) { /* unread */ }
  // Wave 4a (table family), needle-free, measured live 2026-09-24 (table probes 1-2): every table
  // through the public GetAllTables / GetRow / GetCell; per cell its content text (the editor ends
  // it with '\\t' or '\\r\\n', a merged cell joins its paragraphs with '\\r\\n'), its element count,
  // whether it holds ONLY paragraphs made ONLY of runs (a hyperlink, a note reference or a bookmark
  // marker is a non-run child), and the effective text/paragraph properties of its FIRST paragraph.
  //
  // Wave 4c (column probe 1, 2026-09-24): the font family is read per RUN, not from the paragraph
  // range. A cell paragraph made by the editor starts with an EMPTY run in the default font, so the
  // paragraph range's GetFontFamily() is undefined even on a uniform Courier New cell; the public
  // run.GetRange().GetTextPr().GetFontFamily() of the NON-EMPTY runs is exact. Runs that disagree
  // -> 'MIXED' (never one invented family); no non-empty run -> the paragraph range's value.
  function cellFirstParagraphFont(p) {
    const fams = new Set();
    for (let j = 0; j < p.GetElementsCount(); j += 1) {
      const ch = p.GetElement(j);
      if (!ch || ch.GetClassType() !== 'run' || String(ch.GetText(textOpts) || '') === '') continue;
      const rp = ch.GetRange().GetTextPr();
      const f = rp && typeof rp.GetFontFamily === 'function' ? rp.GetFontFamily() : undefined;
      fams.add(f ? String(f) : '');
    }
    if (fams.size > 1) return 'MIXED';
    if (fams.size === 1) return [...fams][0] || undefined;
    const pr = p.GetRange().GetTextPr();
    const f = pr && typeof pr.GetFontFamily === 'function' ? pr.GetFontFamily() : undefined;
    return f ? String(f) : undefined;
  }
  function paragraphFormat(p) {
    const format = {};
    const tp = p.GetRange().GetTextPr();
    const tget = k => (tp && typeof tp[k] === 'function' ? tp[k]() : undefined);
    for (const [key, g] of [['bold', 'GetBold'], ['italic', 'GetItalic'], ['underline', 'GetUnderline'], ['strike', 'GetStrikeout']]) { const v = tget(g); if (typeof v === 'boolean') format[key] = v; }
    const ff = cellFirstParagraphFont(p); if (ff) format.fontFamily = ff;
    const fs = tget('GetFontSize'); if (fs !== undefined && fs !== null && Number.isFinite(Number(fs))) { const v = Number(fs); format.fontSize = v / 2; }
    const st = p.GetStyle(); if (st && st.GetName()) format.style = String(st.GetName());
    const pp = p.GetParaPr(); const jc = pp ? pp.GetJc() : undefined; if (jc !== undefined && jc !== null) format.alignment = String(jc);
    // GH #317: tabs -- the SAME ParaPr.ToJSON().tabs read + /20 (twips -> points) conversion the
    // body-paragraph reader below already uses (W09-1b/1c MEASURED); this function is shared by
    // the header/footer (Wave 5) and table-cell paragraph reads, so both gain the field additively.
    // GH #317 LIVE FAIL (docx-gh317-header-footer-tabs-product round 1): a header-paragraph
    // format.tabs OBJECT ARRAY wipes the WHOLE surrounding callCommand result (sections came back
    // null on this branch, vs a readable result on main for the SAME doc) -- the SAME transport-
    // escape class gnpq2 already measured for a top-level table's nested tables (nestedTablesJson).
    // Shipped as a JSON STRING instead; inflateTabsJson (readLive -> richOutcome) turns it back
    // into format.tabs on the Node side, for BOTH consumers of this shared function.
    if (pp && typeof pp.ToJSON === 'function') {
      try {
        const raw = pp.ToJSON();
        const ptj = typeof raw === 'string' ? JSON.parse(raw) : raw;
        if (ptj && typeof ptj === 'object') {
          const tabs = Array.isArray(ptj.tabs)
            ? ptj.tabs.map(t => ({ pos: Number.isFinite(Number(t && t.pos)) ? Number(t.pos) / 20 : null, align: t && typeof t.val === 'string' ? t.val : null }))
            : [];
          format.tabsJson = JSON.stringify(tabs);
        }
      } catch (_) { /* format.tabsJson absent -- no ToJSON or an unparsable result, never a guessed value */ }
    }
    return format;
  }
  // W04-6 (the LIVE catch): these three consts + tblFormatOf() MUST be declared BEFORE
  // the docInfo.tables = (...).map(...) call below -- that map runs SYNCHRONOUSLY and calls
  // tblFormatOf(t) immediately, so if this block is declared AFTER (as W04-5 had it), the consts
  // are still in the TEMPORAL DEAD ZONE at call time: a ReferenceError, caught by the outer
  // try/catch, silently discards docInfo.tables ENTIRELY -- breaking every table family's read
  // (table, table-row, table-column, merge-split, format_table alike), not just table-format's own
  // fields. LIVE run1 caught this as 'tables-unreadable' on every round; fail-closed, no write, no
  // corruption -- but a landed version of this bug would have broken every DOCX table operation.
  //
  // W04-4 (MEASURED): per table, the table-level tblPr fields through the public
  // ToJSON() -- a JSON STRING, parsed once (never relied on as an object directly; the W04-4
  // probe's own style-object read confirmed ToJSON() returns a string there too). Each of the
  // 6 fields fails UNOBSERVABLE independently (never one failure dragging another field down,
  // same discipline as read1 above): a missing ToJSON, an unparsable string, or a missing tblPr
  // leaves ALL 6 unobservable (there is nothing to extract from); a missing SUB-key (e.g. no
  // border set on an edge, no cellMargin on an edge, no tblStyle) is a successfully-read ABSENT
  // value ('null'), not UNOBSERVABLE -- the read worked, it just found nothing there.
  //
  // Border key-mapping (MEASURED): ToJSON's tblBorders renames ONLY left/right to
  // start/end; top/bottom/insideH/insideV keep their name. The SAVED XML, independently, keeps
  // w:left/w:right -- the rename exists ONLY in this ToJSON() read, nowhere else. cellMargins
  // has NO such rename (left/right keep their name in ToJSON too, confirmed).
  const BORDER_EDGES = ['top', 'bottom', 'left', 'right', 'insideH', 'insideV'];
  const BORDER_JSON_KEY = { left: 'start', right: 'end' };
  const MARGIN_EDGES = ['top', 'right', 'bottom', 'left'];
  function tblFormatOf(t) {
    let tblPr;
    try {
      if (typeof t.ToJSON !== 'function') return { borders: 'UNOBSERVABLE:no-such-getter', shading: 'UNOBSERVABLE:no-such-getter', cellMargins: 'UNOBSERVABLE:no-such-getter', indent: 'UNOBSERVABLE:no-such-getter', width: 'UNOBSERVABLE:no-such-getter', style: 'UNOBSERVABLE:no-such-getter' };
      const raw = t.ToJSON();
      const obj = typeof raw === 'string' ? JSON.parse(raw) : raw;
      tblPr = obj && obj.tblPr;
      if (!tblPr || typeof tblPr !== 'object') return { borders: 'UNOBSERVABLE:no-tblPr', shading: 'UNOBSERVABLE:no-tblPr', cellMargins: 'UNOBSERVABLE:no-tblPr', indent: 'UNOBSERVABLE:no-tblPr', width: 'UNOBSERVABLE:no-tblPr', style: 'UNOBSERVABLE:no-tblPr' };
    } catch (e) {
      const reason = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80);
      return { borders: reason, shading: reason, cellMargins: reason, indent: reason, width: reason, style: reason };
    }
    const borders = {};
    for (const edge of BORDER_EDGES) {
      try {
        const key = BORDER_JSON_KEY[edge] || edge;
        const b = tblPr.tblBorders && tblPr.tblBorders[key];
        borders[edge] = b && typeof b === 'object' ? { value: b.value, sz: b.sz, space: b.space, color: b.color && typeof b.color === 'object' ? { auto: b.color.auto, r: b.color.r, g: b.color.g, b: b.color.b } : null } : null;
      } catch (e) { borders[edge] = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    }
    let shading;
    try { const s = tblPr.shd; shading = s && typeof s === 'object' ? { val: s.val, fill: s.fill, color: s.color } : null; } catch (e) { shading = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    const cellMargins = {};
    for (const edge of MARGIN_EDGES) {
      try { const m = tblPr.tblCellMar && tblPr.tblCellMar[edge]; cellMargins[edge] = m && typeof m === 'object' ? { type: m.type, w: m.w } : null; } catch (e) { cellMargins[edge] = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    }
    let indent;
    try { indent = typeof tblPr.tblInd === 'number' && Number.isFinite(tblPr.tblInd) ? tblPr.tblInd : (tblPr.tblInd === undefined ? null : 'UNOBSERVABLE:non-numeric-read'); } catch (e) { indent = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    let width;
    try { const w = tblPr.tblW; width = w && typeof w === 'object' ? { type: w.type, w: w.w } : null; } catch (e) { width = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    let style;
    try { style = tblPr.tblStyle === undefined ? null : tblPr.tblStyle; } catch (e) { style = 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    return { borders, shading, cellMargins, indent, width, style };
  }
  // The tables list is the document TOP-LEVEL tables in document order, found by the element walk (gntv1 LIVE: the walk finds them and the cell holding a nested table is
  // still there). GetAllTables() also lists the nested tables, so its length differed from the HTML projection (top-level only) and every table family refused with
  // table-read-shape-mismatch. all is a table GetAllTables() position: the bridge grid read keeps that index space (top-level index + the nested tables seen so far).
  // A throwing element is NAMED (tablesUnobservable) and the list stays absent -- never a silently narrowed list.
  // One table cell as the product reads it; depth 0 = a top-level table, a nested table is read one level deeper (at most NESTED_READ_DEPTH levels).
  const NESTED_READ_DEPTH = 3;
  // GH #451 U2: the per-CELL formatting read. cell.ToJSON() (LIVE-measured on prod, GH #451 U1b) returns a JSON STRING whose ROOT is the cell property
  // object { type:'tableCellPr', shd, tcBorders, tcMar } -- there is NO tcPr wrapper. tcBorders renames ONLY left/right to start/end (the SAME rename tblBorders
  // has, BORDER_JSON_KEY above); tcMar keeps left/right. A missing sub-key is a successfully read ABSENT value (null); a missing/throwing/unparsable ToJSON
  // is a NAMED UNOBSERVABLE for the whole cell, never a guessed empty format. The ToJSON walk is BOUNDED (CELL_FORMAT_BUDGET cells per read): a huge table
  // reads its first cells and names the cap on the rest, never an unbounded walk.
  // TRANSPORT (GH #451 U2, LIVE FAIL on prod /10): the cell format handed over as a NESTED OBJECT (borders -> edge -> color -> r/g/b, three-four levels under the cell) wipes the
  // WHOLE surrounding callCommand result once a cell actually carries formatting (read_tables -> tables null) -- the SAME transport-escape class as nestedTablesJson and
  // format.tabsJson above. It therefore leaves the page as a JSON STRING (cellFormatJson); inflateCellFormats (readLive -> richOutcome) turns it back into cell.cellFormat.
  let cellFormatBudget = 400;
  function cellFormatOf(cellObj) {
    if (cellFormatBudget <= 0) return 'UNOBSERVABLE:cell-format-cap';
    cellFormatBudget -= 1;
    let pr;
    try {
      if (typeof cellObj.ToJSON !== 'function') return 'UNOBSERVABLE:no-such-getter';
      const raw = cellObj.ToJSON();
      pr = typeof raw === 'string' ? JSON.parse(raw) : raw;
      if (!pr || typeof pr !== 'object') return 'UNOBSERVABLE:no-cell-pr';
    } catch (e) { return 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    const colorOf = c => (c && typeof c === 'object' ? { auto: c.auto, r: c.r, g: c.g, b: c.b } : null);
    const borders = {};
    for (const edge of BORDER_EDGES.slice(0, 4)) {
      try { const b = pr.tcBorders && pr.tcBorders[BORDER_JSON_KEY[edge] || edge]; borders[edge] = b && typeof b === 'object' ? { value: b.value, sz: b.sz, color: colorOf(b.color) } : null; }
      catch (e) { borders[edge] = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    }
    let shading;
    try { const s = pr.shd; shading = s && typeof s === 'object' ? { val: s.val, fill: colorOf(s.fill) } : null; } catch (e) { shading = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    const margins = {};
    for (const edge of MARGIN_EDGES) {
      try { const m = pr.tcMar && pr.tcMar[edge]; margins[edge] = m && typeof m === 'object' ? { type: m.type, w: m.w } : null; } catch (e) { margins[edge] = 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80); }
    }
    return { borders, shading, margins };
  }
  // GH #417 U4: the per-RUN character format of ONE table-cell paragraph -- the child runs through paragraph.GetElement(j) and each run's run.GetRange().GetTextPr() getters (the SAME getter
  // path the body-run read above measured; probe: test/live/docx-gh417-u1-cell-text-format-technique-probe.live.cjs OBSERVE_BODY). Empty runs (the editor's leading empty run) carry no text and are
  // skipped. Anything the read cannot see is NAMED, never guessed: a non-run child (hyperlink / field / bookmark ...) or more than 60 children -> an 'UNOBSERVABLE:<reason>' string instead of the list.
  // Handed over as a JSON STRING (runsJson), the GH #317 / gnpq2 transport rule: an object ARRAY inside paraFormats can wipe the whole callCommand result; inflateParaRunsJson turns it back.
  function paragraphRuns(p) {
    try {
      const n = p.GetElementsCount();
      if (n > 60) return 'UNOBSERVABLE:too-many-children:' + n;
      const runs = [];
      for (let j = 0; j < n; j += 1) {
        const ch = p.GetElement(j);
        const cls = ch && typeof ch.GetClassType === 'function' ? ch.GetClassType() : null;
        if (cls !== 'run') return 'UNOBSERVABLE:non-run-child:' + cls;
        const text = String(ch.GetText(textOpts) || '');
        if (text === '') continue;
        const rp = ch.GetRange().GetTextPr();
        const g = k => (rp && typeof rp[k] === 'function' ? rp[k]() : undefined);
        const f = {};
        for (const [key, gt] of [['bold', 'GetBold'], ['italic', 'GetItalic'], ['underline', 'GetUnderline'], ['strike', 'GetStrikeout']]) { const v = g(gt); if (typeof v === 'boolean') f[key] = v; }
        const ff = g('GetFontFamily'); if (ff) f.fontFamily = String(ff);
        const fs = g('GetFontSize'); if (fs !== undefined && fs !== null && Number.isFinite(Number(fs))) f.fontSize = Number(fs) / 2;
        runs.push({ text, format: f });
      }
      return runs;
    } catch (e) { return 'UNOBSERVABLE:run-read: ' + String((e && e.message) || e).slice(0, 80); }
  }
  ${includeTableDimensions ? TABLE_DIMENSIONS_READ_JS : ''}
  function readCell(cellObj, depth) {
      const content = cellObj.GetContent();
      const m = content.GetElementsCount();
      let simple = m > 0;
      for (let i = 0; i < m; i += 1) {
        const e = content.GetElement(i);
        if (!e || e.GetClassType() !== 'paragraph') { simple = false; continue; }
        for (let j = 0; j < e.GetElementsCount(); j += 1) { const ch = e.GetElement(j); if (!ch || ch.GetClassType() !== 'run') simple = false; }
      }
      const first = m > 0 ? content.GetElement(0) : null;
      const format = first && first.GetClassType() === 'paragraph' ? paragraphFormat(first) : {};
      // Wave 4d (merge/split probe 1): a merged cell keeps EACH source paragraph with its own runs
      // and alignment -- the per-paragraph text and format, read the same way as the first's
      const paraFormats = [];
      for (let i = 0; i < m; i += 1) { const e = content.GetElement(i); if (e && e.GetClassType() === 'paragraph') { const pf = { text: String(e.GetText(textOpts) || ''), format: paragraphFormat(e) }; if (depth === 0) pf.runsJson = JSON.stringify(paragraphRuns(e)); paraFormats.push(pf); } }
      // GH #289: the non-plain content types of the cell's paragraphs (a field, an image ...), the union, sorted
      const inlineSet = new Set();
      for (let i = 0; i < m; i += 1) { const e = content.GetElement(i); if (e && e.GetClassType() === 'paragraph') for (const t of inlineTypesOf(e)) inlineSet.add(t); }
      const info = { text: String(content.GetText(textOpts) || ''), paragraphs: m, simple, format, paraFormats, inline: [...inlineSet].sort(), cellFormatJson: JSON.stringify(cellFormatOf(cellObj)) };
      // nested tables of this cell (read_tables returns them bound to the holding cell); absent when the cell holds none. A throw here names itself on THIS cell only.
      try {
        const nested = [];
        for (let i = 0; i < m; i += 1) { const e = content.GetElement(i); if (e && e.GetClassType() === 'table') nested.push(e); }
        if (nested.length > 0) {
          const read = depth >= NESTED_READ_DEPTH ? 'UNOBSERVABLE:nested-depth-limit' : nested.map(nt => readTableRows(nt, depth + 1));
          // gnpq2 LIVE (DS 9.3.5): a top-level table carrying its nested tables as OBJECTS does not come back through the callCommand callback (undefined, the whole
          // query lost); the same tables without them and the nested part alone both do. So the holding cell of a TOP-LEVEL table hands its nested tables over as a JSON
          // string (nestedTablesJson); readLive (richOutcome -> inflateNestedTables) turns it back into cell.nestedTables. Deeper levels sit inside that string.
          if (depth === 0 && Array.isArray(read)) info.nestedTablesJson = JSON.stringify(read); else info.nestedTables = read;
        }
      } catch (e) { info.nestedTables = 'UNOBSERVABLE:nested-table: ' + String((e && e.message) || e).slice(0, 80); }
      return info;

  }
  function readTableRows(tb, depth) {
    const nrows = [];
    for (let r = 0; r < tb.GetRowsCount(); r += 1) {
      const row = tb.GetRow(r);
      const ncells = [];
      for (let c = 0; c < row.GetCellsCount(); c += 1) ncells.push(readCell(row.GetCell(c), depth));
      nrows.push(ncells);
    }
    return { rows: nrows };
  }
  const walkedTables = [];
  let tablesWalkFailure = null;
  const countNestedIn = tb => {
    let k = 0;
    for (let r = 0; r < tb.GetRowsCount(); r += 1) {
      const row = tb.GetRow(r);
      for (let c = 0; c < row.GetCellsCount(); c += 1) {
        const content = row.GetCell(c).GetContent();
        for (let e = 0; e < content.GetElementsCount(); e += 1) { const x = content.GetElement(e); if (x && x.GetClassType() === 'table') k += 1 + countNestedIn(x); }
      }
    }
    return k;
  };
  try {
    let nestedSeen = 0;
    const bodyCount = doc.GetElementsCount();
    for (let i = 0; i < bodyCount; i += 1) {
      let el;
      try {
        el = doc.GetElement(i);
        if (el && el.GetClassType() === 'table') { walkedTables.push({ t: el, all: walkedTables.length + nestedSeen }); nestedSeen += countNestedIn(el); }
      } catch (e) { tablesWalkFailure = 'UNOBSERVABLE:table-walk: element ' + i + ': ' + String((e && e.message) || e).slice(0, 80); break; }
    }
  } catch (e) { tablesWalkFailure = 'UNOBSERVABLE:table-walk: ' + String((e && e.message) || e).slice(0, 80); }
  if (tablesWalkFailure !== null) docInfo.tablesUnobservable = tablesWalkFailure;
  try {
    if (tablesWalkFailure === null) docInfo.tables = ${sl ? '__sliceTables(walkedTables, w => {' : 'walkedTables.map(w => {'}
      const t = w.t;
      const rows = [];
      for (let r = 0; r < t.GetRowsCount(); r += 1) {
        const row = t.GetRow(r);
        const cells = [];
        for (let c = 0; c < row.GetCellsCount(); c += 1) cells.push(readCell(row.GetCell(c), 0));
        rows.push(cells);
      }
      // M5 gate 8 -> W-B1920-C1 cutover: the CALCULATED grid column widths through
      // docx.table.effectiveGrid.read/v1 ONLY -- no internal calculated-grid fallback. null =
      // unread (bridge failure or an invalid shape); the split family then refuses a column split
      // before dispatch, exactly as it did for an unverified-build internal read.
      const gridRead = rd(${JSON.stringify(BRIDGE_CAPABILITIES.DOCX_TABLE_GRID_READ)}, { table: w.all });
      const gridCalc = gridRead && Array.isArray(gridRead.gridCalc) ? gridRead.gridCalc : null;
      // TRANSPORT (the cellFormatJson class): the dimensions are a deep object (rows -> cells -> width), so they leave the page as a JSON STRING; inflateTableDimensions (richOutcome) restores table.dimensions
      return { rows, gridCalc, format: tblFormatOf(t)${includeTableDimensions ? ', dimensionsJson: JSON.stringify(tblDimensionsOf(t))' : ''} };
    });
  } catch (_) { /* unread */ }
${sl ? '  if (__next !== null) return { paragraphs: out, document: { tables: docInfo.tables }, searchFailures, next: __next, fp: __fp() };\n' : ''}  // W04-4 (MEASURED): the table-style NAME-to-id mapping a 'style' request needs BEFORE
  // dispatch (classify()/resolve() see only this passively-read list, never calling GetAllStyles()
  // themselves). Selection discipline matches the probe exactly: GetType()==='table' only, and the
  // id is the style object's OWN ToJSON().styleId (a bare number, measured) -- never re-derived or
  // guessed. A style missing a name or whose ToJSON does not parse is skipped, not defaulted.
  try {
    docInfo.tableStyles = (doc.GetAllStyles() || []).filter(s => { try { return typeof s.GetType === 'function' && s.GetType() === 'table'; } catch (_) { return false; } }).map(s => {
      let name = null; let styleId = null;
      try { name = typeof s.GetName === 'function' ? String(s.GetName()) : null; } catch (_) { name = null; }
      try { const raw = typeof s.ToJSON === 'function' ? s.ToJSON() : null; const obj = typeof raw === 'string' ? JSON.parse(raw) : raw; styleId = obj && obj.styleId !== undefined ? obj.styleId : null; } catch (_) { styleId = null; }
      return { name, styleId };
    }).filter(s => s.name !== null && s.styleId !== null);
  } catch (_) { docInfo.tableStyles = null; }
  // GH #268b: the images -- doc.GetAllImages() + the page-side projection of ApiDrawing.ToJSON() (docx-images-read.cjs); the image BYTES ToJSON carries never leave the editor.
  ${IMAGES_READ_CALL}
  // GH #309: the DrawingML shapes -- doc.GetAllShapes() availability + the paragraph-level GetAllDrawingObjects() walk (docx-shapes-read.cjs); a shape paragraph has no text, so the per-paragraph read never sees it.
  ${SHAPES_READ_CALL}
  // GH #323: the native charts -- the paragraph-level GetAllDrawingObjects() walk (class 'chart') + the chart's own ToJSON series projection (docx-charts-read.cjs).
  ${CHARTS_READ_CALL}
  // GH #420: content controls (w:sdt) -- doc.GetAllContentControls() + the typed value-getter probes (docx-content-controls-read.cjs).
  ${CONTENT_CONTROLS_READ_CALL}
  // Wave 5 (header/footer probes 1-2, 2026-09-25): the HTML projection shows NO header/footer text,
  // so every section is read through the public GetSections / GetHeader(v, false) /
  // GetFooter(v, false) -- false: a read never creates a part. Per section, per kind, per variant:
  // null = the section has no part of its own; else the part's paragraphs (text + format) and
  // whether it holds ONLY paragraphs made ONLY of runs. The section object is a new wrapper per
  // call (GetFinalSection() !== GetSections()[i]), so the identity is the index.
  try {
    const partOf = hf => {
      if (!hf) return null;
      const m = hf.GetElementsCount();
      let simple = m > 0;
      // GH #289 H-05: a part of paragraphs of runs AND tables -- each table's cell texts, in element order (the paragraph
      // mode leaves them alone and proves it); anything else makes withTables false
      let runsOnly = true;
      let other = false;
      const tables = [];
      const paras = [];
      for (let i = 0; i < m; i += 1) {
        const e = hf.GetElement(i);
        if (e && e.GetClassType() === 'table') {
          simple = false;
          try {
            const rows = [];
            for (let r = 0; r < e.GetRowsCount(); r += 1) { const row = e.GetRow(r); const cs = []; for (let c = 0; c < row.GetCellsCount(); c += 1) cs.push(String(row.GetCell(c).GetContent().GetText(textOpts) || '')); rows.push(cs); }
            tables.push({ at: i, rows });
          } catch (_) { other = true; }
          continue;
        }
        if (!e || e.GetClassType() !== 'paragraph') { simple = false; other = true; continue; }
        // GH #317: tracked per-paragraph (not just the part-level simple/runsOnly above) so the text
        // read below knows whether EVERY child of THIS paragraph is a run before trusting a join of
        // the run texts over the paragraph's own GetText().
        let allRuns = true;
        for (let j = 0; j < e.GetElementsCount(); j += 1) { const ch = e.GetElement(j); if (!ch || ch.GetClassType() !== 'run') { simple = false; runsOnly = false; allRuns = false; } }
        // M5 gate 6 (owner decision 1 after 28947): the EFFECTIVE properties of every run (public
        // run.GetRange().GetTextPr(), the read header/footer probe 2 used) -- the replacement guard
        // compares them with what the full replacement yields. A throwing read -> runs null (unread).
        let runs = [];
        try {
          for (let j = 0; j < e.GetElementsCount(); j += 1) {
            const ch = e.GetElement(j);
            if (!ch || ch.GetClassType() !== 'run') continue;
            const tp = ch.GetRange().GetTextPr();
            const g = k => (tp && typeof tp[k] === 'function' ? tp[k]() : undefined);
            const rr = { text: String(ch.GetText(textOpts) || ''), bold: g('GetBold'), italic: g('GetItalic'), underline: g('GetUnderline'), strike: g('GetStrikeout'), fontFamily: g('GetFontFamily'), fontSize: g('GetFontSize') };
            // GH #316: the SAME shared colorHex normalizer the body-run reader already uses (line
            // ~330 above) -- header/footer runs carried no color field at all until now.
            const col = colorHex(g('GetColor')); if (col) rr.color = col;
            // GH #317 step 4: a run-level drawing flag -- a run that carries a drawing (no text of
            // its own) is otherwise indistinguishable from an empty run for any OTHER reason (a
            // prior probe mistook an empty-text run for a drawing). First shipped as the SAME
            // inline-type walk already used at PARAGRAPH level (inlineTypesOf below), applied to
            // EACH RUN -- LIVE FAIL: an object/array value THIS DEEP (paras[i].runs[j].inline) wipes
            // the WHOLE surrounding callCommand result (header/footer's sections came back null),
            // the SAME transport-escape class already measured for nestedTablesJson and
            // format.tabsJson. PRIMITIVE this time -- a plain boolean needs no Node-side inflate.
            rr.hasDrawing = inlineTypesOf(ch).some(t => ['blipFill', 'image', 'paraDrawing'].includes(t));
            runs.push(rr);
          }
        } catch (_) { runs = null; }
        // GH #317 (HYPOTHESIS, not yet LIVE-confirmed by this candidate -- the real-tab-character
        // LIVE probe measured that a run's own GetText() carries a literal tab while the
        // PARAGRAPH's own GetText() drops it): when every child of this paragraph is a run and
        // the run read above did not throw, build the paragraph's text by JOINING the run texts (each
        // already read through the SAME textOpts) instead of trusting the paragraph's own GetText() --
        // a field/drawing run's own GetText() reads '' (unchanged from before), so a paragraph with a
        // PAGE field or an image joins to the SAME text it always did. Any paragraph this join cannot
        // safely cover (a non-run child, or a thrown run read) keeps the untouched GetText() fallback.
        const joinedText = allRuns && Array.isArray(runs) ? runs.map(r => r.text).join('') : null;
        paras.push({ text: joinedText !== null ? joinedText : String(e.GetText(textOpts) || ''), format: paragraphFormat(e), runs, inline: inlineTypesOf(e) });
      }
      return { paragraphs: m, simple, paras, tables, withTables: tables.length > 0 && runsOnly && !other };
    };
    ${sectionVariantState ? `// B21 (M11.5e.4, owner decision after owner channel): the title-page and even/odd flags have no public getter;
    // they are read through the word /3 Bridge READ capability docx.section.variantState.read/v1 -- no direct internal
    // fallback. Any gate/capability/shape failure gives 'UNAVAILABLE:bridge-unavailable' for BOTH flags, never a guess;
    // the family then refuses a variant write before dispatch.
    const __eoB21Unavailable = { titlePage: 'UNAVAILABLE:bridge-unavailable', evenAndOdd: 'UNAVAILABLE:bridge-unavailable' };
    const variant = (sec, index) => {
      const v = rd(${JSON.stringify(BRIDGE_CAPABILITIES.DOCX_SECTION_VARIANT_STATE_READ)}, { section: index });
      return v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'evenAndOdd,titlePage' && typeof v.titlePage === 'boolean' && typeof v.evenAndOdd === 'boolean' ? v : __eoB21Unavailable;
    };` : ''}
    ${noteNumberingState ? `// GH #481 U2b: footnote/endnote numbering (numFmt/numStart/numRestart/pos, both kinds) has no
    // public getter either (GH #412) -- read through the word /10 Bridge READ capability
    // docx.notes.numbering.read/v1, PER SECTION (document-scope writes land as a per-section
    // override on every section, GH #481 U1-U1d, so a per-section read proves a document-scope
    // write's effect too). Any gate/capability/shape failure gives 'UNAVAILABLE:bridge-unavailable'
    // for BOTH note kinds, never a guess; the family's own classify()/verifyPrimitive() refuse a
    // named unobservable rather than claim a match.
    // GH #481 U2c (LIVE finding, a disposable rev10c-candidate test instance): the per-
    // section object literal below has NO try/catch of its own around this field -- every OTHER
    // field in this same object (variant(), read1/readArr/readStr via pageSetupOf) already
    // follows the file's own established convention (a call that may throw is caught AT ITS OWN
    // call site, named, never left to abort the surrounding section/array read, see this file's
    // header comment on 'named' above) -- this one call was the single exception. Wrapped now,
    // defensively, for the SAME reason: whatever the live root cause of the observed absence
    // turns out to be, a thrown exception from this ONE field can no longer propagate out of the
    // section literal and silently discard sections -- it becomes a NAMED 'UNAVAILABLE:threw:...'
    // instead, on both kinds, matching the gate/capability/shape-failure fallback's own shape.
    const __eoGh481NoteNumUnavailable = { footnote: 'UNAVAILABLE:bridge-unavailable', endnote: 'UNAVAILABLE:bridge-unavailable' };
    const noteNumbering = (sec, index) => {
      try {
        const v = rd(${JSON.stringify(BRIDGE_CAPABILITIES.DOCX_GH481_NOTES_NUMBERING_READ)}, { scope: 'section', sectionIndex: index });
        return v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'endnote,footnote' ? v : __eoGh481NoteNumUnavailable;
      } catch (e) {
        const msg = 'UNAVAILABLE:threw:' + String((e && e.message) || e).slice(0, 80);
        return { footnote: msg, endnote: msg };
      }
    };` : ''}
    ${documentProtectionState ? `// GH #428 B3: the document's own write-protection state has no public getter; it is read through the word /7
    // Bridge READ capability docx.document.protection.read/v1, document-scoped (once, not per-section). ANY gate/
    // capability/shape failure collapses the WHOLE field to a NAMED 'UNOBSERVABLE:<reason>' string, never a guessed
    // "not protected" -- the adapter-level gate this feeds must tell "confirmed unprotected" apart from "could not
    // confirm" (the SAME whole-field fallback trackChanges already uses below, not variant's per-flag one above).
    docInfo.protection = (() => {
      const r = __eoBridgeRead(${JSON.stringify(BRIDGE_CAPABILITIES.DOCUMENT_PROTECTION_READ.id)}, ${BRIDGE_CAPABILITIES.DOCUMENT_PROTECTION_READ.version}, ${JSON.stringify(DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_ENTRIES)}, {}, ${JSON.stringify(BRIDGE_CAPABILITIES.DOCUMENT_PROTECTION_READ.valueType)});
      if (!r.ok) return 'UNOBSERVABLE:' + (r.reason || 'bridge-unavailable');
      const v = r.value;
      const editOk = v && (v.edit === null || ['comments', 'forms', 'readOnly', 'trackedChanges', 'unknown'].indexOf(v.edit) >= 0);
      if (!v || typeof v !== 'object' || typeof v.present !== 'boolean' || !editOk
        || !(v.enforcement === null || typeof v.enforcement === 'boolean') || !(v.rawEdit === null || typeof v.rawEdit === 'number')) return 'UNOBSERVABLE:shape-mismatch';
      return { present: v.present, edit: v.edit, enforcement: v.enforcement, rawEdit: v.rawEdit };
    })();` : `docInfo.protection = ${protectionUnavailable};`}
    ${noteNumberingState ? `// GH #481 U2b: the document-level numbering sample (Get{Footnote,Endnote}Pr()), read ONCE --
    // document-scoped, not per-section (the per-section read above already proves a document-scope
    // write's effect on every section; this is the DIRECT document-level sample, for the cases
    // STORED_CHECKS named NOT_APPLICABLE:no-document-sourced-section in the U1 evidence).
    docInfo.noteNumberingDocument = (() => {
      try {
        const v = rd(${JSON.stringify(BRIDGE_CAPABILITIES.DOCX_GH481_NOTES_NUMBERING_READ)}, { scope: 'document' });
        return v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'endnote,footnote' ? v : 'UNAVAILABLE:bridge-unavailable';
      } catch (e) { return 'UNAVAILABLE:threw:' + String((e && e.message) || e).slice(0, 80); }
    })();` : `docInfo.noteNumberingDocument = ${noteNumUnavailable};`}
    // M5 gate 6: the document's DEFAULT text properties (public ApiDocument.GetDefaultTextPr) -- the run
    // properties a full replacement falls back to. Absent / throwing / non-scalar -> null (unread); the
    // header/footer family then refuses every EXISTING-part replacement before dispatch.
    try {
      const dt = typeof doc.GetDefaultTextPr === 'function' ? doc.GetDefaultTextPr() : null;
      const ff = dt && typeof dt.GetFontFamily === 'function' ? dt.GetFontFamily() : undefined;
      const fz = dt && typeof dt.GetFontSize === 'function' ? dt.GetFontSize() : undefined;
      docInfo.defaultText = typeof ff === 'string' && typeof fz === 'number' ? { fontFamily: ff, fontSize: fz } : null;
    } catch (_) { docInfo.defaultText = null; }
    // GH #418: document-level tracked-changes state (public ApiDocument.IsTrackRevisions /
    // GetReviewReport), read BEFORE any dispatch -- the text-selector write families refuse a
    // write on a document carrying ANY tracked change (global track mode on, or an existing
    // review-report entry of any Type/author) without ever reaching a mutating call.
    // pendingRevisionCount counts EVERY entry, every Type (TextAdd/TextRem/TextPr/ParaPr/...),
    // every author -- format-tracking counts too (U1 decision: the v1 gate is document-wide, not
    // paragraph-scoped). textChanges carries only the TextAdd/TextRem entries (author + the
    // exact Value string) -- the two types read_text's own revision-exclusion needs. A failure at
    // any point leaves the WHOLE field 'UNOBSERVABLE:<reason>' (never a guessed zero or false): the
    // write-side gate treats an unobservable state as a refusal too (fail-closed), never a pass.
    try {
      const trackModeOn = typeof doc.IsTrackRevisions === 'function' ? doc.IsTrackRevisions() : null;
      if (typeof trackModeOn !== 'boolean') throw new Error('IsTrackRevisions did not return a boolean');
      const raw = doc.GetReviewReport();
      const json = raw && typeof raw.ToJSON === 'function' ? raw.ToJSON() : null;
      const report = json ? JSON.parse(json) : null;
      if (!report || typeof report !== 'object') throw new Error('GetReviewReport().ToJSON() did not return an object');
      // GH #469 (Track Changes 2/10): every entry, every Type (TextAdd/TextRem/TextPr/ParaPr/...),
      // never just the two text-bearing ones -- allChanges carries them ALL, with the two
      // additional fields a LIVE run confirmed the sanitized GetReviewReport().ToJSON() entry
      // exposes: Date and ReviewedElement. Each is already JSON-safe (it crossed the
      // .ToJSON()/JSON.parse() boundary, never a live engine reference the way the RAW
      // asc_GetTrackRevisionsReportByAuthors() path would be) -- safePrimitive is a defensive
      // SECOND check anyway, same discipline as every other field in this file: never let an
      // unexpected shape become a silently-wrong value. authorSeq is this entry's own 0-based
      // position within ITS AUTHOR's report[author] array -- the ONLY ordering axis measured
      // stable across a reopen and a later edit (the per-author order and set were unchanged);
      // the CROSS-author order was never measured, so read-tools.cjs's derived-identifier
      // sequence number is scoped to (author, paragraph), not to this array's own flat position.
      const safePrimitive = v => (v === null || typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean' ? v : (v === undefined ? null : 'UNOBSERVABLE:non-primitive'));
      let pendingRevisionCount = 0;
      const textAdd = [];
      const textRem = [];
      const allChanges = [];
      for (const author of Object.keys(report)) {
        const changes = Array.isArray(report[author]) ? report[author] : [];
        changes.forEach((ch, authorSeq) => {
          pendingRevisionCount += 1;
          // GH #418 fix (a LIVE finding off GH #479 U6): reviewedElement is
          // additive here -- the SAME field allChanges below already carries for this exact
          // ch, never re-derived. inventory.cjs's own revisionInfoOf() uses it to bind a
          // deletion/insertion to the ONE paragraph it actually belongs to, instead of matching
          // by text value alone across the whole document (see that function's own header
          // comment for the read-side bug this closes).
          if (ch && ch.Type === 'TextAdd') textAdd.push({ author: String(author), text: String(ch.Value || ''), reviewedElement: safePrimitive(ch.ReviewedElement) });
          else if (ch && ch.Type === 'TextRem') textRem.push({ author: String(author), text: String(ch.Value || ''), reviewedElement: safePrimitive(ch.ReviewedElement) });
          allChanges.push({
            author: String(author),
            type: ch && ch.Type !== undefined ? String(ch.Type) : 'UNOBSERVABLE:no-type',
            value: ch ? String(ch.Value || '') : '',
            date: ch ? safePrimitive(ch.Date) : null,
            reviewedElement: ch ? safePrimitive(ch.ReviewedElement) : null,
            authorSeq,
          });
        });
      }
      docInfo.trackChanges = { trackModeOn, pendingRevisionCount, textChanges: { TextAdd: textAdd, TextRem: textRem }, allChanges };
    } catch (e) { docInfo.trackChanges = 'UNOBSERVABLE:trackChanges: ' + String((e && e.message) || e).slice(0, 80); }
    // GH #422 S1 TOC detection (the card's own U3 instruction, points 1-2, from its own U2a LIVE
    // round): the card's own measurement found the one block-level SDT's PUBLIC getter surface
    // (GetTag/GetAlias) empty, with the docPartGallery marker only in the engine's internally
    // stored sdtPr -- NOT reachable that way. The order here: (1) try each content control's own
    // ToJSON() for a docPartObj/docPartGallery key anywhere in its tree; (2) if none expose it,
    // docInfo.toc stays null (NEM-MERT: unconfirmed, never inferred from a 'PAGEREF _Toc...' text
    // pattern -- the card's own explicit prohibition, since a hand-typed PAGEREF can carry a
    // _Toc-named bookmark too). CONFIRMED (GH #422 v10, U4 LIVE PASS 6/6): ToJSON() DOES surface
    // the marker for a real TOC's SDT -- a real refresh (R3) and a real toc-not-identifiable
    // refusal on a TOC-less document (R4) both landed through this exact walk on a production DS.
    docInfo.toc = (() => {
      try {
        const ccs = typeof doc.GetAllContentControls === 'function' ? (doc.GetAllContentControls() || []) : null;
        if (!Array.isArray(ccs)) return null;
        for (let i = 0; i < ccs.length; i += 1) {
          const cc = ccs[i];
          try {
            if (typeof cc.ToJSON !== 'function') continue;
            const raw = cc.ToJSON(false, false);
            const o = typeof raw === 'string' ? JSON.parse(raw) : raw;
            if (!o || typeof o !== 'object') continue;
            // docPartGallery is typically NESTED inside docPartObj (the OOXML shape:
            // <w:docPartObj><w:docPartGallery w:val="..."/></w:docPartObj>) -- the walk never stops
            // early on finding docPartObj, so it keeps descending and can still pick up a
            // docPartGallery value further down the SAME branch.
            let gallery = null;
            let foundGallery = false;
            let foundObj = false;
            const walk = (v, depth) => {
              if (!v || typeof v !== 'object' || depth > 12) return;
              if (!foundGallery && Object.prototype.hasOwnProperty.call(v, 'docPartGallery')) {
                foundGallery = true;
                gallery = typeof v.docPartGallery === 'string' ? v.docPartGallery : null;
              }
              if (Object.prototype.hasOwnProperty.call(v, 'docPartObj')) foundObj = true;
              for (const k of Object.keys(v)) walk(v[k], depth + 1);
            };
            walk(o, 0);
            if (foundGallery || foundObj) {
              // GH #422 v6 (the card's own U4 LIVE review, point 3): the TOC's own rendered entry
              // texts, read through the SAME GetContent() -> paragraph-element walk the card's
              // own U2a LIVE probe already used -- this is what lets a write-verification compare
              // whether the TOC now reflects the current headings without re-parsing stored XML.
              // null (never an empty array) when GetContent()/the element walk itself is
              // unavailable or throws -- unconfirmed, not confirmed empty.
              let entryTexts = null;
              try {
                const content = typeof cc.GetContent === 'function' ? cc.GetContent() : null;
                if (content && typeof content.GetElementsCount === 'function') {
                  entryTexts = [];
                  for (let k = 0; k < content.GetElementsCount(); k += 1) {
                    const inner = content.GetElement(k);
                    if (inner && typeof inner.GetClassType === 'function' && inner.GetClassType() === 'paragraph' && typeof inner.GetText === 'function') {
                      entryTexts.push(String(inner.GetText({ Numbering: false }) || ''));
                    }
                  }
                }
              } catch (_) { entryTexts = null; }
              return { present: true, index: i, gallery, entryTexts };
            }
          } catch (_) { /* this control's ToJSON unread -- try the next one */ }
        }
        return null;
      } catch (_) { return null; }
    })();
    // W11: page-setup, PUBLIC getters only, confirmed live (docx-w11-1a-section-
    // reflection-probe.live.cjs / docx-w11-1b-section-write-probe.live.cjs). EACH getter
    // in its own try, same pattern as flag() above: a missing or throwing getter sets ONLY that
    // field to 'UNOBSERVABLE:<reason>' -- never a default number -- and never drags any other
    // field down with it.
    const read1 = (obj, name) => {
      try {
        if (!obj || typeof obj[name] !== 'function') return 'UNOBSERVABLE:no-such-getter';
        const v = obj[name]();
        return typeof v === 'number' && Number.isFinite(v) ? v : 'UNOBSERVABLE:non-numeric-read';
      } catch (e) { return 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    };
    // W11-4: GetColumnsSpaces() IS independently re-readable (confirmed live, session +
    // two reopens, docs/evidence/docx-w11-1b-section-write-20261007.json R2/R3) -- the earlier
    // belief that only GetColumnsWidths (a DERIVED value) existed was wrong; GetColumnsCount's
    // sibling array getter was simply never checked. Same per-field discipline as read1: a
    // non-array, or any non-numeric element, is UNOBSERVABLE, never a guessed array.
    const readArr = (obj, name) => {
      try {
        if (!obj || typeof obj[name] !== 'function') return 'UNOBSERVABLE:no-such-getter';
        const v = obj[name]();
        if (!Array.isArray(v) || !v.every(x => typeof x === 'number' && Number.isFinite(x))) return 'UNOBSERVABLE:non-numeric-array-read';
        return v.slice();
      } catch (e) { return 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    };
    // GH #313: a section's own break TYPE (nextPage/continuous/...) -- read the SAME way as the
    // other page-setup fields, one call, no cross-call identity needed (sec comes straight from
    // the SAME doc.GetSections() array this whole pass already holds).
    const readStr = (obj, name) => {
      try {
        if (!obj || typeof obj[name] !== 'function') return 'UNOBSERVABLE:no-such-getter';
        const v = obj[name]();
        return typeof v === 'string' && v ? v : 'UNOBSERVABLE:non-string-read';
      } catch (e) { return 'UNOBSERVABLE:' + String(e && e.message || e).slice(0, 80); }
    };
    const pageSetupOf = sec => ({
      pageWidth: read1(sec, 'GetPageWidth'),
      pageHeight: read1(sec, 'GetPageHeight'),
      margins: {
        top: read1(sec, 'GetPageMarginTop'), right: read1(sec, 'GetPageMarginRight'),
        bottom: read1(sec, 'GetPageMarginBottom'), left: read1(sec, 'GetPageMarginLeft'),
      },
      columnsCount: read1(sec, 'GetColumnsCount'),
      columnsSpaces: readArr(sec, 'GetColumnsSpaces'),
      // GH #466 U1-G12 (LIVE, u466g12-probe-live.json): GetColumnsWidths reads the written widths of an UNEQUAL layout (it is DERIVED from size / margins for an equal one -- the stored <w:cols> is the verdict)
      columnsWidths: readArr(sec, 'GetColumnsWidths'),
      startPageNumber: read1(sec, 'GetStartPageNumber'),
      // GH #464 U1c-b: the header / footer distance (twips; LIVE-measured, GH #464 U1c-a: ApiSection.Get/SetHeaderDistance + Get/SetFooterDistance exist, the getter equals the stored w:pgMar)
      headerDistance: read1(sec, 'GetHeaderDistance'),
      footerDistance: read1(sec, 'GetFooterDistance'),
      type: readStr(sec, 'GetType'),
    });
    const sectionsArr = doc.GetSections() || [];
    // GH #313 R1 review (LIVE-measured, zero): a per-paragraph
    // closingBlockIndex walk based on comparing paragraph.GetSection() results was tried here and
    // REMOVED. The walk's OWN self-validating sanity check (comparing its derived section count to
    // sectionsArr.length) worked exactly as designed: on the real DS, paragraph.GetSection() returns
    // a NEW, never-equal wrapper even between IMMEDIATELY ADJACENT paragraphs in the SAME section --
    // so the check degraded to UNOBSERVABLE on every single read, including a one-section document.
    // No consumer sees that as a defect report; it always costs the full-body walk for nothing.
    // section-break-insert.cjs's classify/verify is therefore rebuilt on section COUNT plus the
    // type field only, informed by a follow-up surface/identity probe
    // (test/live/docx-gh313-section-identity-probe.live.cjs) before the walk (or any replacement)
    // is reinstated.
    docInfo.sections = sectionsArr.map((sec, index) => {
      const one = { index, header: {}, footer: {}, ${variantFields}, ${noteNumberingField}, ...pageSetupOf(sec) };
      for (const v of ['default', 'even', 'title']) { one.header[v] = partOf(sec.GetHeader(v, false)); one.footer[v] = partOf(sec.GetFooter(v, false)); }
      return one;
    });
  } catch (_) { /* unread */ }
  // W-10 (style DEFINITIONS, CORRECTED after LIVE run1 showed every round
  // verify-uncertain): styles are identified by NAME, never styleId -- ToJSON() does NOT carry
  // a styleId field (measured live, W10-1c: "a ToJSON-ban styleId NINCS, a fajlban van");
  // doc.GetStyle(name) is the session-side identity. ToJSON itself can be a STRING (the W07-6
  // lesson) -- typeof-guarded before JSON.parse, never assumed to be an object.
  //
  // The FIRST version of this block read the style's own GetTextPr()/GetParaPr() GETTERS
  // directly -- that surface was NEVER independently measured (only the matching SETTERS were,
  // W10-1b/1c/W10-2, write-only) and LIVE run1 confirmed it is NOT readable: every
  // round came back verify-uncertain, because every getter degraded to UNOBSERVABLE. The review named
  // the ALREADY-MEASURED fix: the style's ToJSON() itself carries readable rPr/pPr sub-fields,
  // confirmed live AFTER A REOPEN (W10-1c evidence R2, docs/evidence/
  // docx-w10-1c-style-write-run2-20261007.json, + the W10-2 SetColor/SetSpacingAfter evidence):
  //   rPr.b = true | rPr.sz = <half-points, the SAME unit as SetFontSize's own argument>
  //   rPr.color = { auto, r, g, b }  (the Builder's RGB(255,0,0) call -> r:255 g:0 b:0)
  //   pPr.jc = 'center' | pPr.ind.left = <twips> | pPr.spacing.after = <twips>
  //     (pPr.spacing.afterAutoSpacing appears ONLY when SetSpacingAfter's 2nd arg was true --
  //     v1 always passes false, so this key is not read here)
  // CORRECTED (LIVE run2): rPr.sz is in the SAME unit as SetFontSize's own
  // WRITE argument (half-points) -- but the family's task-facing size field (inside 'text')
  // is PT (the SAME convention indentLeft/spacingAfter already externalize at, and the one
  // lower() converts FROM when writing, size times 2). The read side must convert BACK
  // (divide by 2), the same way indentLeft/spacingAfter already divide by 20 (twips -> pt)
  // below -- the earlier comment here ('SAME unit, no conversion') was WRONG: that is true
  // for the WRITE argument, not for round-tripping the read back into the task-facing pt
  // field. LIVE run2 measured the exact mismatch: a requested size of 26pt wrote rPr.sz=52
  // (half-pt, correct), but the UN-halved read compared 52 against the requested 26 and
  // never matched -- every define_style/modify_style round with a size field was uncertain
  // for this reason alone.
  // A key ABSENT from rPr/pPr is the style's OWN value NOT explicitly set (inherited from its
  // base style) -- named 'inherited', never guessed as a default or treated as UNOBSERVABLE
  // (UNOBSERVABLE stays reserved for a genuine read failure: no ToJSON method, a throw, or a
  // parse failure -- cases where inheritance cannot even be distinguished from a read error).
  try {
    const styleIdOf = {};
    const hex2 = n => Number(n).toString(16).padStart(2, '0').toUpperCase();
    const colorOf = (c) => {
      if (!c || typeof c !== 'object') return 'UNOBSERVABLE:non-object-color';
      if (c.auto === true) return 'auto';
      if (Number.isInteger(c.r) && Number.isInteger(c.g) && Number.isInteger(c.b)) return hex2(c.r) + hex2(c.g) + hex2(c.b);
      return 'UNOBSERVABLE:unrecognized-color-shape';
    };
    const styleOf = (name) => {
      // W-10 (LIVE run4): doc.GetStyle(<unknown name>) was MEASURED to NOT return
      // null -- it falls back to the 'Normal' style object. A match is only valid when the
      // returned style's own GetName() equals the REQUESTED name exactly; otherwise treat it as
      // not-found. The SAME guard applies in buildTargetedStyleQuery's verbatim copy below.
      const raw = typeof doc.GetStyle === 'function' ? doc.GetStyle(name) : null;
      const st = raw && typeof raw.GetName === 'function' && raw.GetName() === name ? raw : null;
      if (!st) return null;
      let tj = null;
      let tjReadFailed = false;
      try {
        const rawTj = typeof st.ToJSON === 'function' ? st.ToJSON() : null;
        tj = typeof rawTj === 'string' ? JSON.parse(rawTj) : rawTj;
        if (!tj || typeof tj !== 'object') tjReadFailed = true;
      } catch (_) { tj = null; tjReadFailed = true; }
      if (tjReadFailed) {
        const u = 'UNOBSERVABLE:no-readable-ToJSON';
        return { name, identity: null, text: { bold: u, size: u, color: u, italic: u, underline: u, strike: u, fontFamily: u, language: u }, paragraph: { align: u, indentLeft: u, spacingAfter: u, spacingBefore: u, indentRight: u, indentFirstLine: u, keepNext: u, keepLines: u, pageBreakBefore: u, lineSpacing: u, lineSpacingRule: u, lineHeight: u } };
      }
      const identity = { name: typeof tj.name === 'string' ? tj.name : null,
        basedOn: tj.basedOn === undefined ? null : tj.basedOn,
        // GH #292 S4 (LIVE, docs/evidence/gh292s4-next-link-internal-probe-20261022.json): next / link are styleIds in the same ToJSON, resolved to names below
        next: tj.next === undefined ? null : tj.next, link: tj.link === undefined ? null : tj.link,
        styleType: typeof tj.styleType === 'string' ? tj.styleType : null };
      // GH #292 S3 (LIVE, docs/evidence/gh292-style-definition-probe-20261021.json): basedOn is the base style's ToJSON styleId, never its name --
      // the name is resolved after the enumeration below (basedOnName), from the styleIds this read itself saw
      if (tj.styleId !== undefined && tj.styleId !== null) styleIdOf[name] = String(tj.styleId);
      const rPr = tj.rPr && typeof tj.rPr === 'object' ? tj.rPr : null;
      const pPr = tj.pPr && typeof tj.pPr === 'object' ? tj.pPr : null;
      const bold = !rPr ? 'inherited' : (!('b' in rPr) ? 'inherited' : !!rPr.b);
      const size = !rPr ? 'inherited' : (!('sz' in rPr) ? 'inherited' : (typeof rPr.sz === 'number' && Number.isFinite(rPr.sz) ? rPr.sz / 2 : 'UNOBSERVABLE:non-numeric-sz'));
      const color = !rPr ? 'inherited' : (!('color' in rPr) ? 'inherited' : colorOf(rPr.color));
      const ind = pPr && pPr.ind && typeof pPr.ind === 'object' ? pPr.ind : null;
      const spacing = pPr && pPr.spacing && typeof pPr.spacing === 'object' ? pPr.spacing : null;
      // GH #292 S6 (LIVE): a style's ToJSON reads left / right / justify as 'start' / 'end' / 'both' -- normalized to the task-facing names
      const align = !pPr ? 'inherited' : (!('jc' in pPr) ? 'inherited' : (typeof pPr.jc === 'string' ? ({ start: 'left', end: 'right', both: 'justify' }[pPr.jc] || pPr.jc) : 'UNOBSERVABLE:non-string-jc'));
      const indentLeft = !ind ? 'inherited' : (!('left' in ind) ? 'inherited' : (typeof ind.left === 'number' && Number.isFinite(ind.left) ? ind.left / 20 : 'UNOBSERVABLE:non-numeric-ind-left'));
      const spacingAfter = !spacing ? 'inherited' : (!('after' in spacing) ? 'inherited' : (typeof spacing.after === 'number' && Number.isFinite(spacing.after) ? spacing.after / 20 : 'UNOBSERVABLE:non-numeric-spacing-after'));
      // GH #292 S1 / S2 (LIVE, docs/evidence/gh292-style-definition-probe-20261021.json): the further keys a style's ToJSON carries --
      // rPr i / u / strike (booleans), rFonts.ascii; pPr spacing.before, ind.right, ind.firstLine (twips; negative = a hanging indent),
      // keepNext / keepLines / pageBreakBefore (booleans). An absent key reads 'inherited', as above.
      const flag = (o, k) => (!o ? 'inherited' : (!(k in o) ? 'inherited' : !!o[k]));
      const twipsPt = (o, k, why) => (!o ? 'inherited' : (!(k in o) ? 'inherited' : (typeof o[k] === 'number' && Number.isFinite(o[k]) ? o[k] / 20 : 'UNOBSERVABLE:' + why)));
      const fonts = rPr && rPr.rFonts && typeof rPr.rFonts === 'object' ? rPr.rFonts : null;
      const fontFamily = !rPr ? 'inherited' : (!fonts || !('ascii' in fonts) ? 'inherited' : (typeof fonts.ascii === 'string' ? fonts.ascii : 'UNOBSERVABLE:non-string-font'));
      // GH #324 (LIVE): a style's ToJSON carries language as rPr.lang.val (an OBJECT, unlike bold/
      // size/color's flat keys) -- 'not a real BCP-47 tag' is NOT this read's problem: the setter
      // itself silently drops an unrecognized string (measured: no rPr.lang key at all), so
      // 'inherited' and 'never written' are indistinguishable here, exactly as intended.
      const language = !rPr ? 'inherited' : (!('lang' in rPr) ? 'inherited' : (rPr.lang && typeof rPr.lang === 'object' && typeof rPr.lang.val === 'string' ? rPr.lang.val : 'UNOBSERVABLE:non-string-lang-val'));
      // GH #466 U1-G10 (LIVE, u466g10-probe-live.json): a style's ToJSON pPr.spacing carries { line, lineRule } (twentieths of a point; lineRule auto | exact | atLeast). The ParaPr getters THROW on a style, so this is the in-session
      // observation only -- the verdict of a modify_style line spacing is the SAVED styles.xml. A multiple (auto) and a height (exact / atLeast) are exclusive; the other reads 'inherited'.
      const lineOf = (o) => {
        if (!o || !('line' in o)) return { lineSpacing: 'inherited', lineSpacingRule: 'inherited', lineHeight: 'inherited' };
        if (typeof o.line !== 'number' || !Number.isFinite(o.line)) return { lineSpacing: 'UNOBSERVABLE:non-numeric-spacing-line', lineSpacingRule: 'UNOBSERVABLE:non-numeric-spacing-line', lineHeight: 'UNOBSERVABLE:non-numeric-spacing-line' };
        const rule = typeof o.lineRule === 'string' ? o.lineRule : 'auto';
        return rule === 'exact' || rule === 'atLeast' ? { lineSpacing: 'inherited', lineSpacingRule: rule, lineHeight: o.line / 20 } : { lineSpacing: o.line / 240, lineSpacingRule: rule, lineHeight: 'inherited' };
      };
      const more = { text: { italic: flag(rPr, 'i'), underline: flag(rPr, 'u'), strike: flag(rPr, 'strike'), fontFamily, language },
        paragraph: { spacingBefore: twipsPt(spacing, 'before', 'non-numeric-spacing-before'), indentRight: twipsPt(ind, 'right', 'non-numeric-ind-right'),
          indentFirstLine: twipsPt(ind, 'firstLine', 'non-numeric-ind-first-line'), keepNext: flag(pPr, 'keepNext'), keepLines: flag(pPr, 'keepLines'), pageBreakBefore: flag(pPr, 'pageBreakBefore'), ...lineOf(spacing) } };
      return {
        name, identity,
        text: { bold, size, color, ...more.text },
        paragraph: { align, indentLeft, spacingAfter, ...more.paragraph },
      };
    };
    const all = typeof doc.GetAllStyles === 'function' ? (doc.GetAllStyles() || []) : [];
    docInfo.styles = {};
    for (const st of all) {
      try {
        const nm = typeof st.GetName === 'function' ? String(st.GetName()) : null;
        if (nm) docInfo.styles[nm] = styleOf(nm);
      } catch (_) { /* skip this one style */ }
    }
    // GH #292 S3: basedOn styleId -> the base style's NAME, among the styles enumerated here; a base this enumeration did not see is named, never guessed
    const nameOfId = {}; for (const [nm, sid] of Object.entries(styleIdOf)) nameOfId[sid] = nm;
    for (const v of Object.values(docInfo.styles)) if (v && v.identity) {
      const nameOf = (id, why) => (id === null ? null : (Object.prototype.hasOwnProperty.call(nameOfId, String(id)) ? nameOfId[String(id)] : 'UNOBSERVABLE:' + why));
      v.identity.basedOnName = nameOf(v.identity.basedOn, 'base-style-not-enumerated');
      v.identity.nextName = nameOf(v.identity.next, 'next-style-not-enumerated'); v.identity.linkName = nameOf(v.identity.link, 'linked-style-not-enumerated');
    }
  } catch (_) { /* unread */ }
  return { paragraphs: out, document: docInfo, searchFailures${sl ? ', next: __next, fp: __fp()' : ''} };
} catch (err) { return { error: String(err) }; }
`;
}
const PROPERTY_QUERY = propertyQuery();

/**
 * What readLive hands the product from the page-side property query. The query's outer catch returns { error }, and a failed call returns { ok: false, outcome, error }: either way
 * `paragraphs` and `document` used to become null with NOTHING saying why (g266v1 ROUND4B / gbolv1: every rich field and the bookmark list null, in a document whose pieces all read fine).
 * `richUnobservable` is now the NAMED reason ('UNOBSERVABLE:<where>: <message>'), absent when the query read both parts; the payload stays ok:true so the HTML-only reads keep working.
 *
 * gntw3 (nested-table document, 2026-10-19): the query's own script never legitimately returns null -- it
 * always ends `return { paragraphs, document, searchFailures }` or `return { error }` (offline-VM confirmed
 * on a 3-top-level + 1-nested-table document: no throw, no leaked API object anywhere in the tree, fully
 * JSON.stringify-able). So a `props.ok === true` call whose own `result` is `null` means the callCommand
 * callback fired with NO value at all -- it escaped the native bridge before runInEditor's `r === undefined
 * ? null : r` line turned the missing value into null -- not "the script computed and returned an empty or
 * malformed read". Named on its own, ahead of the generic branches, so the symptom reads "the result never
 * arrived" instead of the misleading "no paragraphs array" (which reads as a shape problem on a result that
 * was actually never received).
 */
/**
 * inflateNestedTables(document) -> the same document with every top-level holding cell's `nestedTablesJson` string turned back into `cell.nestedTables` (the page hands it
 * over as a string, see readCell); an unparseable string is NAMED ('UNOBSERVABLE:nested-table-json: <message>'), never dropped. Cells without it are untouched.
 */
function inflateNestedTables(document) {
  if (!document || !Array.isArray(document.tables)) return document;
  for (const t of document.tables) {
    for (const row of (t && Array.isArray(t.rows) ? t.rows : [])) {
      for (const c of (Array.isArray(row) ? row : [])) {
        if (!c || typeof c.nestedTablesJson !== 'string') continue;
        try { c.nestedTables = JSON.parse(c.nestedTablesJson); } catch (e) { c.nestedTables = `UNOBSERVABLE:nested-table-json: ${String((e && e.message) || e).slice(0, 80)}`; }
        delete c.nestedTablesJson;
      }
    }
  }
  return document;
}

/**
 * inflateTabsJson(document) -> the same document with every paragraph's `format.tabsJson` string (paragraphFormat's GH #317 transport
 * workaround -- the SAME class as nestedTablesJson above) turned back into `format.tabs`: header/footer paragraphs
 * (document.sections[].header/footer[variant].paras[]) AND table-cell paragraphs (document.tables[].rows[][].format and .paraFormats[].format,
 * INCLUDING nested tables -- walked after inflateNestedTables has already turned THEIR OWN JSON string back into objects, so the two
 * inflaters must run in that order, as richOutcome below does). An unparseable string is NAMED ('UNOBSERVABLE:tabs-json: <message>'), never
 * dropped. A format without the key is untouched.
 */
function inflateFormatTabsJson(format) {
  if (!format || typeof format !== 'object' || typeof format.tabsJson !== 'string') return;
  try { format.tabs = JSON.parse(format.tabsJson); } catch (e) { format.tabs = `UNOBSERVABLE:tabs-json: ${String((e && e.message) || e).slice(0, 80)}`; }
  delete format.tabsJson;
}
function inflateCellTabsJson(cell) {
  if (!cell || typeof cell !== 'object') return;
  inflateFormatTabsJson(cell.format);
  for (const pf of (Array.isArray(cell.paraFormats) ? cell.paraFormats : [])) inflateFormatTabsJson(pf && pf.format);
  for (const nt of (Array.isArray(cell.nestedTables) ? cell.nestedTables : [])) {
    for (const row of (nt && Array.isArray(nt.rows) ? nt.rows : [])) {
      for (const c of (Array.isArray(row) ? row : [])) inflateCellTabsJson(c);
    }
  }
}
function inflateTabsJson(document) {
  if (!document || typeof document !== 'object') return document;
  for (const t of (Array.isArray(document.tables) ? document.tables : [])) {
    for (const row of (t && Array.isArray(t.rows) ? t.rows : [])) {
      for (const c of (Array.isArray(row) ? row : [])) inflateCellTabsJson(c);
    }
  }
  for (const sec of (Array.isArray(document.sections) ? document.sections : [])) {
    for (const kind of ['header', 'footer']) {
      const part = sec && sec[kind];
      if (!part || typeof part !== 'object') continue;
      for (const variant of Object.keys(part)) {
        const p = part[variant];
        if (p && Array.isArray(p.paras)) for (const para of p.paras) inflateFormatTabsJson(para && para.format);
      }
    }
  }
  return document;
}

/**
 * inflateCellFormats(document) -> the same document with every cell's `cellFormatJson` string turned back into `cell.cellFormat` (the page hands it over as a string, see
 * readCell), at every depth (top-level cells AND the cells of tables already inflated into cell.nestedTables); an unparseable string is NAMED, never dropped.
 */
function inflateCellFormats(document) {
  const walkTables = tables => {
    for (const t of (Array.isArray(tables) ? tables : [])) {
      for (const row of (t && Array.isArray(t.rows) ? t.rows : [])) {
        for (const c of (Array.isArray(row) ? row : [])) {
          if (!c) continue;
          if (typeof c.cellFormatJson === 'string') {
            try { c.cellFormat = JSON.parse(c.cellFormatJson); } catch (e) { c.cellFormat = `UNOBSERVABLE:cell-format-json: ${String((e && e.message) || e).slice(0, 80)}`; }
            delete c.cellFormatJson;
          }
          if (Array.isArray(c.nestedTables)) walkTables(c.nestedTables);
        }
      }
    }
  };
  if (document && Array.isArray(document.tables)) walkTables(document.tables);
  return document;
}

/**
 * inflateParaRunsJson(document) -> the same document with every top-level table-cell paragraph's `runsJson` string (GH #417 U4: the per-run character format, handed over as a string for the
 * transport reason named in readCell) turned back into `paraFormats[i].runs` ([{ text, format }] | an 'UNOBSERVABLE:<reason>' string); an unparseable string is NAMED, never dropped.
 */
function inflateParaRunsJson(document) {
  if (!document || !Array.isArray(document.tables)) return document;
  for (const t of document.tables) {
    for (const row of (t && Array.isArray(t.rows) ? t.rows : [])) {
      for (const c of (Array.isArray(row) ? row : [])) {
        for (const pf of (c && Array.isArray(c.paraFormats) ? c.paraFormats : [])) {
          if (!pf || typeof pf.runsJson !== 'string') continue;
          try { pf.runs = JSON.parse(pf.runsJson); } catch (e) { pf.runs = `UNOBSERVABLE:runs-json: ${String((e && e.message) || e).slice(0, 80)}`; }
          delete pf.runsJson;
        }
      }
    }
  }
  return document;
}

/**
 * inflateTableDimensions(document) -> the same document with every top-level table's `dimensionsJson` string turned back into `table.dimensions` (GH #450 U2; the page hands it over as
 * a string, see the table read, for the same transport reason as cellFormatJson); an unparseable string is NAMED, never dropped.
 */
function inflateTableDimensions(document) {
  for (const t of (document && Array.isArray(document.tables) ? document.tables : [])) {
    if (t && typeof t.dimensionsJson === 'string') {
      try { t.dimensions = JSON.parse(t.dimensionsJson); } catch (e) { t.dimensions = `UNOBSERVABLE:dimensions-json: ${String((e && e.message) || e).slice(0, 80)}`; }
      delete t.dimensionsJson;
    }
  }
  return document;
}

function richOutcome(props) {
  const r = props && props.ok ? props.result : null;
  const paragraphs = r && Array.isArray(r.paragraphs) ? r.paragraphs : null;
  const document = r && r.document && typeof r.document === 'object' ? inflateTableDimensions(inflateParaRunsJson(inflateTabsJson(inflateCellFormats(inflateNestedTables(r.document))))) : null;
  const clip = x => String(x).slice(0, 160);
  let richUnobservable;
  if (!props || !props.ok) richUnobservable = `UNOBSERVABLE:property-query-call: ${clip((props && (props.error || props.outcome)) || 'no result')}`;
  else if (r === null) richUnobservable = 'UNOBSERVABLE:property-query: command-completed with no result value (escaped before delivery, not computed as empty)';
  else if (typeof r.error === 'string') richUnobservable = `UNOBSERVABLE:property-query: ${clip(r.error)}`;
  else if (!paragraphs) richUnobservable = 'UNOBSERVABLE:property-query: no paragraphs array';
  else if (!document) richUnobservable = 'UNOBSERVABLE:property-query: no document object';
  else if (Array.isArray(r.searchFailures) && r.searchFailures.length > 0) richUnobservable = `UNOBSERVABLE:search-throws: paragraph ${r.searchFailures.map(x => x.index).join(', ')}: ${clip(r.searchFailures[0].error)}`;
  return { paragraphs, document, richUnobservable };
}

/**
 * slicedPropertyRead(runInEditor, opts) -> the same { ok, outcome, result: { paragraphs, document, searchFailures } } one
 * propertyQuery call gives, read in time-budgeted slices (see PROPERTY_SLICE_BUDGET_MS). A failed slice is returned as
 * is (richOutcome names it); a slice that does not advance, or slices reporting different document fingerprints, end
 * the read with a NAMED error. Tables are merged in walk order; a slice whose table list is unread leaves it unread.
 */
async function slicedPropertyRead(runInEditor, opts, budgetMs = PROPERTY_SLICE_BUDGET_MS) {
  const fail = error => ({ ok: true, outcome: 'command-completed', result: { error } });
  const fps = new Set();
  const paragraphs = [];
  const searchFailures = [];
  let slices = 0;
  const step = async (part, from) => {
    slices += 1;
    const r = await runInEditor(propertyQuery({ ...opts, slice: { part, from, budgetMs } }));
    const v = r && r.ok ? r.result : null;
    if (!v || typeof v.error === 'string') return { stop: r };
    if (typeof v.fp !== 'string') return { stop: fail(`sliced read: ${part} slice ${from} reported no fingerprint`) };
    fps.add(v.fp);
    if (v.next !== null && !(Number.isInteger(v.next) && v.next > from)) return { stop: fail(`sliced read: ${part} slice ${from} did not advance`) };
    return { v };
  };
  for (let from = 0; ;) {
    const { v, stop } = await step('paragraphs', from);
    if (stop) return stop;
    if (!Array.isArray(v.paragraphs)) return fail(`sliced read: paragraph slice ${from} has no paragraphs array`);
    paragraphs.push(...v.paragraphs);
    if (Array.isArray(v.searchFailures)) searchFailures.push(...v.searchFailures);
    if (v.next === null) break;
    from = v.next;
  }
  let tables = [];
  let document = null;
  for (let from = 0; ;) {
    const { v, stop } = await step('document', from);
    if (stop) return stop;
    const d = v.document && typeof v.document === 'object' ? v.document : null;
    if (!d) return fail(`sliced read: document slice ${from} has no document object`);
    tables = Array.isArray(tables) && Array.isArray(d.tables) ? tables.concat(d.tables) : undefined;
    if (v.next === null) { document = d; break; }
    from = v.next;
  }
  if (fps.size !== 1) return fail(`sliced read: the document changed between slices (${fps.size} fingerprints in ${slices} slices)`);
  const rest = { ...document };
  delete rest.tables;
  return { ok: true, outcome: 'command-completed', result: { paragraphs, document: tables === undefined ? rest : { ...rest, tables }, searchFailures }, slices };
}

/**
 * W-10 (style DEFINITIONS, LIVE run3): `doc.GetAllStyles()` was MEASURED to return
 * ONLY the built-in/default styles -- a style just created via `doc.CreateStyle(name,
 * 'paragraph')` is ABSENT from it, in the SAME session, after a save, and after a reopen,
 * EVEN THOUGH `doc.GetStyle(name)` finds it every time. The `document.styles` map built by
 * PROPERTY_QUERY above is therefore STRUCTURALLY BLIND to any newly created, never-yet-
 * enumerated style -- this is what made every `define_style` round verify-uncertain.
 *
 * DESIGN DECISION (the review asked for one, stated here): a TARGETED, name-by-name read,
 * NOT a parameterized PROPERTY_QUERY. `PROPERTY_QUERY` stays the EXACT SAME frozen string
 * constant it always was (four other files already import it as a plain string --
 * test/static/table-font-read.test.cjs, test/static/m4-closure-gates.test.cjs,
 * test/live/m9-2-read-anatomy.live.cjs, test/live/docx-range-probe.live.cjs -- turning it into
 * a function would break all four for a change that only this ONE family needs). Instead,
 * `readLive(handle, request)` -- a SECOND parameter that was ALREADY plumbed end-to-end
 * (src/core/session/handle.cjs's `readLive` -> `driverOf(handle).readLive(handle, request)`,
 * `request` sourced from `options.observation.live` via `createExecutor(task, { observation })`)
 * but UNUSED until now -- runs this SEPARATE, SMALL, name-targeted query ADDITIONALLY, and
 * merges its results into `document.styles` (by name; a targeted hit WINS over a same-named
 * GetAllStyles() entry, since GetStyle(name) is the measured-reliable identity).
 *
 * `families/style-definition.cjs` exports `styleNamesOf(task)` so ANY caller (this driver's own
 * LIVE harness, and -- once wired -- a real MCP entry point outside this source snapshot) can
 * derive the right `styleNames` from a task's `define_style`/`modify_style` steps without
 * knowing this plumbing's internals.
 *
 * NAMED LIMITATION, NOT SOLVED HERE: `verifyPreservation`'s "every OTHER style unchanged" claim
 * remains bounded to GetAllStyles()'s own enumeration UNION the names THIS task's own
 * operations request -- a THIRD custom style, neither built-in nor named by this task, stays
 * invisible to it. This is the SAME pre-existing enumeration gap, not a new one, and is not
 * closed by this change.
 *
 * NAMED DUPLICATION, NOT REFACTORED HERE: the bold/size/color/align/indentLeft/spacingAfter
 * extraction logic below is a VERBATIM COPY of PROPERTY_QUERY's own `styleOf`/`colorOf`/`hex2`
 * (not factored into a shared fragment, to avoid a nested-backtick restructuring under this
 * unit's time budget -- the SAME backtick-inside-a-template-literal class of bug this session
 * already hit once today). If one copy's unit/shape logic changes, the other needs the SAME
 * change -- flagged, not automated.
 *
 * W-10-7 (LIVE run4): `doc.GetStyle(<name>)` was MEASURED to NOT return null for an
 * unknown name -- it falls back to the `Normal` style object (own diagnostic: a NEG_CONTROL
 * query for a never-created name came back `{found:true, identity:{name:'Normal'}}`). Both
 * `styleOf` copies (PROPERTY_QUERY's own, and this one) now require `GetName() === name` before
 * accepting a `GetStyle` result; `families/style-definition.cjs`'s `commandBody` carries the SAME
 * guard for its `define`/`modify` branches (it independently called `doc.GetStyle(m.name)` and
 * tested bare truthiness, which this fallback made ALWAYS true -- `define` never created a style
 * in LIVE, explaining run1-3's `style-not-found-after-write`).
 */
function buildTargetedStyleQuery(names) {
  return `
try {
  const doc = Api.GetDocument();
  const styleIdOf = {};
  const hex2 = n => Number(n).toString(16).padStart(2, '0').toUpperCase();
  const colorOf = (c) => {
    if (!c || typeof c !== 'object') return 'UNOBSERVABLE:non-object-color';
    if (c.auto === true) return 'auto';
    if (Number.isInteger(c.r) && Number.isInteger(c.g) && Number.isInteger(c.b)) return hex2(c.r) + hex2(c.g) + hex2(c.b);
    return 'UNOBSERVABLE:unrecognized-color-shape';
  };
  const styleOf = (name) => {
    const rawSt = typeof doc.GetStyle === 'function' ? doc.GetStyle(name) : null;
    const st = rawSt && typeof rawSt.GetName === 'function' && rawSt.GetName() === name ? rawSt : null;
    if (!st) return null;
    let tj = null;
    let tjReadFailed = false;
    try {
      const raw = typeof st.ToJSON === 'function' ? st.ToJSON() : null;
      tj = typeof raw === 'string' ? JSON.parse(raw) : raw;
      if (!tj || typeof tj !== 'object') tjReadFailed = true;
    } catch (_) { tj = null; tjReadFailed = true; }
    if (tjReadFailed) {
      const u = 'UNOBSERVABLE:no-readable-ToJSON';
      return { name, identity: null, text: { bold: u, size: u, color: u, italic: u, underline: u, strike: u, fontFamily: u, language: u }, paragraph: { align: u, indentLeft: u, spacingAfter: u, spacingBefore: u, indentRight: u, indentFirstLine: u, keepNext: u, keepLines: u, pageBreakBefore: u, lineSpacing: u, lineSpacingRule: u, lineHeight: u } };
    }
    const identity = { name: typeof tj.name === 'string' ? tj.name : null,
      basedOn: tj.basedOn === undefined ? null : tj.basedOn,
      // GH #292 S4 (LIVE, docs/evidence/gh292s4-next-link-internal-probe-20261022.json): next / link are styleIds in the same ToJSON, resolved to names below
      next: tj.next === undefined ? null : tj.next, link: tj.link === undefined ? null : tj.link,
      styleType: typeof tj.styleType === 'string' ? tj.styleType : null };
    if (tj.styleId !== undefined && tj.styleId !== null) styleIdOf[name] = String(tj.styleId); // GH #292 S3: see PROPERTY_QUERY
    const rPr = tj.rPr && typeof tj.rPr === 'object' ? tj.rPr : null;
    const pPr = tj.pPr && typeof tj.pPr === 'object' ? tj.pPr : null;
    const bold = !rPr ? 'inherited' : (!('b' in rPr) ? 'inherited' : !!rPr.b);
    const size = !rPr ? 'inherited' : (!('sz' in rPr) ? 'inherited' : (typeof rPr.sz === 'number' && Number.isFinite(rPr.sz) ? rPr.sz / 2 : 'UNOBSERVABLE:non-numeric-sz'));
    const color = !rPr ? 'inherited' : (!('color' in rPr) ? 'inherited' : colorOf(rPr.color));
    const ind = pPr && pPr.ind && typeof pPr.ind === 'object' ? pPr.ind : null;
    const spacing = pPr && pPr.spacing && typeof pPr.spacing === 'object' ? pPr.spacing : null;
    // GH #292 S6: the same jc normalization as PROPERTY_QUERY's styleOf
    const align = !pPr ? 'inherited' : (!('jc' in pPr) ? 'inherited' : (typeof pPr.jc === 'string' ? ({ start: 'left', end: 'right', both: 'justify' }[pPr.jc] || pPr.jc) : 'UNOBSERVABLE:non-string-jc'));
    const indentLeft = !ind ? 'inherited' : (!('left' in ind) ? 'inherited' : (typeof ind.left === 'number' && Number.isFinite(ind.left) ? ind.left / 20 : 'UNOBSERVABLE:non-numeric-ind-left'));
    const spacingAfter = !spacing ? 'inherited' : (!('after' in spacing) ? 'inherited' : (typeof spacing.after === 'number' && Number.isFinite(spacing.after) ? spacing.after / 20 : 'UNOBSERVABLE:non-numeric-spacing-after'));
    // GH #292 S1 / S2 (LIVE, docs/evidence/gh292-style-definition-probe-20261021.json): the further keys a style's ToJSON carries --
    // rPr i / u / strike (booleans), rFonts.ascii; pPr spacing.before, ind.right, ind.firstLine (twips; negative = a hanging indent),
    // keepNext / keepLines / pageBreakBefore (booleans). An absent key reads 'inherited', as above.
    const flag = (o, k) => (!o ? 'inherited' : (!(k in o) ? 'inherited' : !!o[k]));
    const twipsPt = (o, k, why) => (!o ? 'inherited' : (!(k in o) ? 'inherited' : (typeof o[k] === 'number' && Number.isFinite(o[k]) ? o[k] / 20 : 'UNOBSERVABLE:' + why)));
    const fonts = rPr && rPr.rFonts && typeof rPr.rFonts === 'object' ? rPr.rFonts : null;
    const fontFamily = !rPr ? 'inherited' : (!fonts || !('ascii' in fonts) ? 'inherited' : (typeof fonts.ascii === 'string' ? fonts.ascii : 'UNOBSERVABLE:non-string-font'));
    // GH #324: see PROPERTY_QUERY's styleOf -- the SAME rPr.lang.val read
    const language = !rPr ? 'inherited' : (!('lang' in rPr) ? 'inherited' : (rPr.lang && typeof rPr.lang === 'object' && typeof rPr.lang.val === 'string' ? rPr.lang.val : 'UNOBSERVABLE:non-string-lang-val'));
    // GH #466 U1-G10: the SAME lineOf as PROPERTY_QUERY's styleOf (a style's ToJSON pPr.spacing { line, lineRule }; the ParaPr getters throw on a style)
    const lineOf = (o) => {
      if (!o || !('line' in o)) return { lineSpacing: 'inherited', lineSpacingRule: 'inherited', lineHeight: 'inherited' };
      if (typeof o.line !== 'number' || !Number.isFinite(o.line)) return { lineSpacing: 'UNOBSERVABLE:non-numeric-spacing-line', lineSpacingRule: 'UNOBSERVABLE:non-numeric-spacing-line', lineHeight: 'UNOBSERVABLE:non-numeric-spacing-line' };
      const rule = typeof o.lineRule === 'string' ? o.lineRule : 'auto';
      return rule === 'exact' || rule === 'atLeast' ? { lineSpacing: 'inherited', lineSpacingRule: rule, lineHeight: o.line / 20 } : { lineSpacing: o.line / 240, lineSpacingRule: rule, lineHeight: 'inherited' };
    };
    const more = { text: { italic: flag(rPr, 'i'), underline: flag(rPr, 'u'), strike: flag(rPr, 'strike'), fontFamily, language },
      paragraph: { spacingBefore: twipsPt(spacing, 'before', 'non-numeric-spacing-before'), indentRight: twipsPt(ind, 'right', 'non-numeric-ind-right'),
        indentFirstLine: twipsPt(ind, 'firstLine', 'non-numeric-ind-first-line'), keepNext: flag(pPr, 'keepNext'), keepLines: flag(pPr, 'keepLines'), pageBreakBefore: flag(pPr, 'pageBreakBefore'), ...lineOf(spacing) } };
    return { name, identity, text: { bold, size, color, ...more.text }, paragraph: { align, indentLeft, spacingAfter, ...more.paragraph } };
  };
  const names = ${JSON.stringify(names)};
  const out = {};
  for (const name of names) { try { out[name] = styleOf(name); } catch (_) { out[name] = null; } }
  // GH #292 S3: basedOn styleId -> name -- first among the targeted styles (a session-created base GetAllStyles is blind to), then, only when
  // still unresolved, the GetAllStyles enumeration (the built-in styles); a base found in neither is named, never guessed
  const nameOfId = {}; for (const [nm, sid] of Object.entries(styleIdOf)) nameOfId[sid] = nm;
  const pending = Object.values(out).filter(v => v && v.identity && [v.identity.basedOn, v.identity.next, v.identity.link].some(id => id !== null && !Object.prototype.hasOwnProperty.call(nameOfId, String(id))));
  if (pending.length && typeof doc.GetAllStyles === 'function') {
    for (const st of (doc.GetAllStyles() || [])) {
      try { const raw = st.ToJSON(); const j = typeof raw === 'string' ? JSON.parse(raw) : raw; if (j && j.styleId !== undefined && j.styleId !== null && typeof st.GetName === 'function') nameOfId[String(j.styleId)] = String(st.GetName()); } catch { /* skip this one style */ }
    }
  }
  const nameOf = (id, why) => (id === null ? null : (Object.prototype.hasOwnProperty.call(nameOfId, String(id)) ? nameOfId[String(id)] : 'UNOBSERVABLE:' + why));
  for (const v of Object.values(out)) if (v && v.identity) {
    v.identity.basedOnName = nameOf(v.identity.basedOn, 'base-style-not-enumerated');
    v.identity.nextName = nameOf(v.identity.next, 'next-style-not-enumerated'); v.identity.linkName = nameOf(v.identity.link, 'linked-style-not-enumerated');
  }
  return out;
} catch (err) { return { error: String(err) }; }
`;
}

/**
 * The M7 save bounds of the DOCX driver -- fixed, never extended at run time; every wait is condition-based.
 * forceSaveAckTimeoutMs: the wait for the editor's LAST saveChanges to be acked before the forceSave request. 120 s
 * (owner GO 2026-10-03, after the 7a1d5ea review): a 67-part / ~111 MB DOCX save was acked ~84 s after the change
 * (docs/evidence/M7-DOCX-WIRING-REVIEW.md 3.2). The confirmation and the close keep the XLSX driver's 30 s: their own
 * measured waits were ~1 s (the forcesave answer) and immediate (the ack is already in at close).
 */
const DOCX_SAVE_BOUNDS = Object.freeze({ forceSaveAckTimeoutMs: 120000, forceSaveConfirmTimeoutMs: 30000, closeAckTimeoutMs: 30000 });

/**
 * GH #474 v2 review fix (prod LIVE run): `browser.close()` has no
 * bound of its own. A renderer wedged by an uncaught page-side exception during dispatch (the
 * same LIVE run's own TypeError in `getUserColorById`) can leave `browser.close()`'s CDP
 * handshake pending FOREVER -- node never exits even after `process.exitCode` is set (the live
 * run: node + headless chrome still running 1h40m later, killed by hand). 30 s, matching this
 * file's own `closeAckTimeoutMs` neighbour above.
 */
const BROWSER_CLOSE_TIMEOUT_MS = 30000;

function createEuroOfficeDocxDriver({ url, user, pass, loadPlaywright, timeoutMs = 60000, pollMs = 100, commandTimeoutMs = 15000,
  // GH #431 U3 (ported from xlsx-driver.cjs's own original fix, 700c4dc1 -- the review decision #3): the
  // open() wait's FIRST attempt on the exact no-ds-event failure (config-host.cjs's own
  // NO_DS_EVENT_PATTERN, via runOpenWithShortRetry) is bounded short rather than the full timeoutMs -- measured
  // live on this card (a reopen 5s after a save fails with no-ds-event the whole 60s window; the SAME
  // reopen at 15s is 10/10 clean), the close-transition race this guards against (a prior editor
  // session's close racing a new product open) resolves well within that margin. The RETRY always gets the
  // full timeoutMs (never shortened), so a genuinely slow large-document open is not newly broken. Safe to
  // retry at all ONLY because nothing has been dispatched to the DS yet at this point in open() -- the same
  // precondition xlsx-driver.cjs's own comment names.
  shortOpenMs = 15000,
  closeAckTimeoutMs = DOCX_SAVE_BOUNDS.closeAckTimeoutMs, forceSaveAckTimeoutMs = DOCX_SAVE_BOUNDS.forceSaveAckTimeoutMs,
  forceSaveConfirmTimeoutMs = DOCX_SAVE_BOUNDS.forceSaveConfirmTimeoutMs,
  // M11.2: the editor-config source (config-source.cjs). The PRODUCT passes the broker source and NO user/pass;
  // absent = the legacy Basic-auth source built from url/user/pass (test/harness only)
  configSource = null,
  // GH #431 U2: attaches the three new page-level listeners (console/pageerror/requestfailed) an open() call
  // builds its OPEN_FAILED `diagnostics` from. Default ON; the LIVE A/B overhead measurement (the review
  // decision #4) constructs a SECOND driver with this `false` on the SAME file, never a runtime env toggle inside open().
  diagnosticsEnabled = true,
  // GH #480 U4b kor2 (review point 4): the SAME broker package source
  // read-tools.cjs's corePropertiesSource already uses (read_tracked_changes' own stableKey
  // derivation, and docx-write-tools.cjs's countDocxPrewriteCensusWithPackage) -- never shared,
  // just the SAME source, called a SECOND time for this own purpose. Absent = the legacy
  // document.url fetch below (test/harness paths that never had a broker to begin with); readPackage()
  // below prefers it the moment it is present, since the document.url path has never been LIVE-proven.
  corePropertiesSource = null,
  }) {
  const source = resolveConfigSource({ configSource, url, user, pass });
  const state = { browser: null, page: null, frame: null, host: null, config: null, runtimeId: null, cacheKey: null, runtimeRefusal: null, saveAck: null, mutated: false, forceSaveOp: null };

  // M11.2: the editor config comes from the config source seam (config-source.cjs) -- the driver never holds a
  // credential of its own; without a configSource the legacy Basic-auth source (test/harness only) is used
  async function fetchConfig(fileId, operation) {
    return source.getEditorConfig({ fileId: String(fileId), operation: operation || null });
  }

  // M11.3b.1: the session's loopback config host is token-protected (config-host.cjs)
  const startHost = startConfigHost;

  const inEditor = fn => state.frame.evaluate(fn);

  /**
   * GH #474 v3 review fix (the v2 review of the LIVE run): `callCommand`'s own callback only
   * covers what happens SYNCHRONOUSLY inside the command function. The LIVE run's TypeError
   * (`window.AscCommon.getUserColorById`, thrown from `Object.getColor`, app.js:1386) surfaced as
   * a raw, uncaught page-side exception -- not as one of this body's own named `*-threw`
   * outcomes -- which means it happened OUTSIDE that synchronous window. Two `window`-level
   * listeners (the SAME public DOM API the page already runs in, no SDK-internal access) now
   * cover that window too -- but they only COLLECT (`pageErrors`), never resolve on their own:
   * `runInEditor` is shared by every DOCX family, and a v2 attempt that finished EARLY on any
   * page-level error risked misreporting a write that actually completed as a failure, which the
   * core would then retry (a double write) -- a worse failure mode than the one being diagnosed.
   * The REAL outcome is still exactly one of `command-completed` / `command-callback-timeout` /
   * `call-threw` / `callcommand-unavailable`, UNCHANGED for every existing family; `pageErrors`
   * (non-empty only when at least one fired) is attached to whichever of those settles, each
   * entry carrying `window.__eoCommandPhase` if a command body set it (optional; track-insert.cjs's
   * commandBody does, see that file) -- the measurement the review asked for, correlated without
   * guessing, and without changing what any existing family's successful or failed dispatch is
   * reported as.
   */
  async function runInEditor(body) {
    return state.frame.evaluate(({ body: src, limit }) => new Promise(resolve => {
      const e = window.editor || (window.Asc || {}).editor;
      if (!e || typeof e.callCommand !== 'function') { resolve({ ok: false, outcome: 'callcommand-unavailable' }); return; }
      let done = false;
      const pageErrors = [];
      const phaseOf = () => (typeof window.__eoCommandPhase === 'string' ? window.__eoCommandPhase : null);
      const onPageError = ev => { pageErrors.push({ error: String((ev && ev.message) || (ev && ev.error && ev.error.message) || ev).slice(0, 500), phase: phaseOf() }); };
      const onRejection = ev => { pageErrors.push({ error: String((ev && ev.reason && (ev.reason.message || ev.reason)) || ev).slice(0, 500), phase: phaseOf() }); };
      window.addEventListener('error', onPageError);
      window.addEventListener('unhandledrejection', onRejection);
      const finish = v => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        window.removeEventListener('error', onPageError);
        window.removeEventListener('unhandledrejection', onRejection);
        resolve(pageErrors.length ? { ...v, pageErrors } : v);
      };
      const timer = setTimeout(() => finish({ ok: false, outcome: 'command-callback-timeout' }), limit);
      try { e.callCommand(new Function(src), true, r => finish({ ok: true, outcome: 'command-completed', result: r === undefined ? null : r })); }
      catch (err) { finish({ ok: false, outcome: 'call-threw', error: String(err && (err.message || err)).slice(0, 500) }); }
    }), { body, limit: commandTimeoutMs });
  }

  /** The session's DS runtime identity -- one canonical bridge handshake (core/runtime-identity.cjs); the URL cache key is diagnostic only. */
  async function establishRuntime() {
    state.cacheKey = cacheKeyOf(state.frame.url());
    const r = await runInEditor(HANDSHAKE_BODY).catch(err => ({ ok: false, outcome: `threw:${String(err && err.message || err).slice(0, 80)}` }));
    const c = r && r.ok ? classifyHandshake(r.result, ACCEPTED_RUNTIMES.docx) : { ok: false, reason: `HANDSHAKE_FAILED:${(r && r.outcome) || 'unknown'}` };
    state.runtimeId = c.ok ? c.runtimeId : null;
    state.runtimeRefusal = c.ok ? null : c.reason;
  }

  async function teardown() {
    const torn = await closeBrowser(state.browser);
    if (state.host) await state.host.close();
    state.browser = state.page = state.frame = state.host = state.saveAck = state.forceSaveOp = state.runtimeId = state.cacheKey = state.runtimeRefusal = null;
    return torn;
  }

  async function canSaveNow() {
    return inEditor(() => {
      const e = window.editor || (window.Asc || {}).editor;
      try {
        const v = typeof e.asc_isDocumentCanSave === 'function' ? e.asc_isDocumentCanSave() : e.canSave;
        return typeof v === 'boolean' ? { ok: true, canSave: v } : { ok: false, canSave: null, detail: 'canSave not boolean' };
      } catch (err) { return { ok: false, canSave: null, detail: String(err) }; }
    });
  }

  const readCanSave = () => canSaveNow().then(r => (r && r.ok ? r.canSave : null), () => null);

  /** READ-REWRITES-STORED U6b/U7: asc_undoAllChanges() on the editor -- the read safety net. Shared by the driver's own undoAllChanges() and the readLive guard below. */
  async function undoAllNow() {
    return inEditor(() => {
      const e = window.editor || (window.Asc || {}).editor;
      try {
        if (!e || typeof e.asc_undoAllChanges !== 'function') return { ok: false, detail: 'asc_undoAllChanges not available' };
        e.asc_undoAllChanges();
        return { ok: true };
      } catch (err) { return { ok: false, detail: String(err) }; }
    });
  }

  // GH #478b U7: the docx-driver uses the SAME forceSave precondition path as xlsx-driver.cjs
  // (confirmForceSave/save-ack.cjs), measured here too.
  // baseEditorsApi.prototype._autoSave never sends on its own when the session is single-person
  // (canUnlockDocument false) AND autoSaveGap is 0 (autosave OFF) -- these five scalars (no
  // content, no names) name WHY a send never started, read defensively, field-by-field, the
  // SAME discipline canSaveNow above already follows.
  async function readEditorState() {
    const pageState = await inEditor(() => {
      const e = window.editor || (window.Asc || {}).editor;
      const safe = v => (v === null || typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean' ? v : 'UNOBSERVABLE:non-primitive');
      if (!e) return { ok: false, detail: 'no-editor-object' };
      try {
        // GH #478b U7: a "collaborative mode" read via the internal engine global would be a NEW
        // direct internal-model dependency (test/static/direct-internal-guard.test.cjs's own
        // owner-decision gate -- the grandfathered legacy set is frozen at EMPTY, so this is not
        // a migration, it is a brand-new use) -- MEASURED by actually running that gate against
        // this exact call before landing, not assumed. Reading `editorConfig.coEditing.
        // mode` instead stays on the SAME public DS integration config object `customization.
        // autosave` below already reads -- a documented integration parameter, never an internal
        // engine getter. UNCONFIRMED whether this editor instance actually populates it; named
        // 'not-set' rather than guessed if it does not.
        const collaborative = e.editorConfig && e.editorConfig.coEditing && typeof e.editorConfig.coEditing.mode === 'string'
          ? e.editorConfig.coEditing.mode : 'UNOBSERVABLE:not-set';
        const customizationAutosave = e.editorConfig && e.editorConfig.customization && 'autosave' in e.editorConfig.customization
          ? safe(e.editorConfig.customization.autosave) : 'UNOBSERVABLE:not-set';
        // GH #478b U8: `editorConfig.mode` -- a DIFFERENT, already-documented integration parameter
        // (EURO-OFFICE-PRODUCT-CREDENTIAL-CONTRACT.md / M12-REFERENCE-BROKER-CONTRACT.md: "Edit-
        // capable = ... editorConfig.mode !== 'view'"), read the SAME defensive way, one level up
        // from `editorConfig.coEditing.mode` above on the SAME `e.editorConfig` object this
        // function already reads -- not a new internal-model dependency, the SAME public
        // integration object. `isViewMode` is the editor's OWN runtime reflection of this (and of
        // whatever ELSE made it decide view-mode); `mode` is what the config at open TIME asked
        // for -- the two can disagree, and U8's own diagnostic purpose is to let a caller see both.
        const mode = e.editorConfig && typeof e.editorConfig.mode === 'string' ? e.editorConfig.mode : 'UNOBSERVABLE:not-set';
        return { ok: true, autoSaveGap: safe(e.autoSaveGap), canUnlockDocument: safe(e.canUnlockDocument), isViewMode: safe(e.isViewMode), collaborative, customizationAutosave, mode };
      } catch (err) { return { ok: false, detail: String(err).slice(0, 200) }; }
    });
    // GH #478b U8 v2 (a LIVE run's own finding): the page's own
    // `window.editor.editorConfig` did NOT carry `mode` live (measured 'UNOBSERVABLE:not-set') --
    // but the DRIVER already holds the NC-issued DS editor config this session was OPENED with
    // (`state.config`, set by `fetchConfig()` above; `state.config.document.key`/`.url` are
    // already read from the SAME object, confirmed by re-reading this file, not guessed). Its own
    // documented keys (EURO-OFFICE-PRODUCT-CREDENTIAL-CONTRACT.md / M12-REFERENCE-BROKER-
    // CONTRACT.md): `editorConfig.mode` ('edit'|'view') and `document.permissions.edit` (bool).
    // Read on the NODE side (never inside `inEditor`'s page context, since `state` is this
    // closure's own variable, not the browser's) -- merged in regardless of whether the PAGE read
    // above succeeded, since this source is independent of it. Lets a caller tell APART whether
    // NC opened the session in view mode to begin with (configMode/configPermissionsEdit) from
    // whether the editor switched to it afterward (isViewMode).
    const cfg = state.config;
    const configMode = cfg && cfg.editorConfig && typeof cfg.editorConfig.mode === 'string' ? cfg.editorConfig.mode : 'UNOBSERVABLE:not-set';
    const configPermissionsEdit = cfg && cfg.document && cfg.document.permissions && typeof cfg.document.permissions.edit === 'boolean' ? cfg.document.permissions.edit : 'UNOBSERVABLE:not-set';
    return { ...pageState, configMode, configPermissionsEdit };
  }

  // GH #220 1b: the GH #100 U1/U3 warm-session surface -- the SAME helper xlsx-driver.cjs's own aliveNow uses
  // (a cheap inEditor evaluate, false on any failure, never throws); docx-driver.cjs had no such helper yet.
  const aliveNow = () => (state.page && state.frame ? inEditor(() => true).then(() => true, () => false) : Promise.resolve(false));

  return {
    readEditorState,
    async open({ fileId, operation = null }) {
      const loaded = loadPlaywright();
      if (!loaded.ok) return { ok: false, detail: loaded.detail || 'playwright unavailable' };
      const attemptOpen = async effectiveTimeoutMs => {
        // GH #431 U2: the open-call clock origin, shared by the page-level listeners (console/pageerror/
        // requestfailed) and the three phase timings below -- NOT the page's own window.__t0 (a separate clock,
        // read back via readDsOpenState's `events`), close enough in practice since both start at page creation.
        // GH #431 U3: one per attemptOpen() CALL (a retry gets its own fresh origin and its own diag), matching
        // xlsx-driver.cjs's own attemptOpen.
        const openT0 = Date.now();
        const phases = {};
        let diag = null;
        try {
          state.config = await fetchConfig(fileId, operation);
          state.host = await startHost(state.config);
          state.browser = await loaded.pw.chromium.launch();
          state.page = await state.browser.newPage({ viewport: { width: 1400, height: 900 } });
          // the editor <-> DS socket of THIS session: the config's DS host and document key (the socket's shardkey)
          state.mutated = false;
          state.forceSaveOp = null;
          state.saveAck = observePage(state.page, dsIdentity(state.config));
          if (diagnosticsEnabled) diag = attachOpenDiagnostics(state.page, openT0);
          const tNav = Date.now();
          await state.page.goto(state.host.url, { waitUntil: 'domcontentloaded', timeout: effectiveTimeoutMs });
          phases.navigateMs = Date.now() - tNav;
          const tReady = Date.now();
          try {
            await state.page.waitForFunction(() => window.__ready === true || window.__error, null, { timeout: effectiveTimeoutMs, polling: pollMs });
            phases.waitReadyMs = Date.now() - tReady;
          } catch {
            phases.waitReadyMs = Date.now() - tReady;
            // GitHub #77: this is reachable only when NEITHER __ready NOR __error ever became truthy in the
            // whole window (onError sets __error, so it resolves the wait above, not this catch) -- read back
            // onWarning/onInfo, or confirm literally nothing arrived
            const dsState = await readDsOpenState(state.page);
            const e = new Error(openWaitFailureDetail(dsState));
            e.name = 'EditorWaitTimeout';
            // GH #431 U2: the OPEN_FAILED diagnostics (the review decision #1) -- built HERE, where dsState/phases
            // are freshest, and carried on the thrown Error so the outer catch does not need to re-derive them.
            e.diagnostics = buildOpenDiagnostics({ dsState, phases, diag, wsEvidence: state.saveAck ? state.saveAck.evidence() : null });
            throw e;
          }
          // Condition-based: the editor is open once its live model answers a non-empty projection.
          const tLive = Date.now();
          const deadline = Date.now() + effectiveTimeoutMs;
          while (Date.now() < deadline) {
            state.frame = state.page.frames().find(f => /documenteditor/.test(f.url())) || null;
            if (state.frame) {
              const live = await inEditor(() => { const e = window.editor || (window.Asc || {}).editor; return !!(e && e.pluginMethod_GetFileHTML && String(e.pluginMethod_GetFileHTML() || '').trim()); }).catch(() => false);
              // GH #431 U2: diagnostics are an OPEN-call concern, never a document-lifetime one -- detach the
              // listeners on a successful open so they do not keep redacting console/request traffic for the
              // rest of the session (the success receipt shape itself is unchanged, per the review decision #1).
              if (live) { if (diag) diag.detach(); await establishRuntime(); return { ok: true, id: `eo-${fileId}-${Date.now()}` }; }
            }
            await state.page.waitForTimeout(pollMs);
          }
          phases.waitLiveModelMs = Date.now() - tLive;
          // GitHub #77: the ready/error wait above resolves as soon as DS reports EITHER __ready or __error --
          // an onError does NOT fail-fast (whether onDocumentReady still arrives afterward is NEM-MERT, so a
          // successful open must not be cut short), which means a real onError lands HERE, not in the catch
          // below. Read back whatever DS reported before the generic message swallows it.
          const dsState = await readDsOpenState(state.page);
          // the DS description is page-reported text -- redacted like every other detail that leaves open()
          const dsDetail = (state.host ? state.host.redact : (x => x))(openWaitFailureDetail(dsState));
          const diagnostics = buildOpenDiagnostics({ dsState, phases, diag, wsEvidence: state.saveAck ? state.saveAck.evidence() : null });
          await teardown();
          return { ok: false, detail: `live editor model not ready (${dsDetail})`, diagnostics };
        } catch (err) {
          // M11.3b.1: a navigation error carries the host URL -- the session token is redacted before anything leaves
          const redact = state.host ? state.host.redact : (x => x);
          // GH #431 U2: a navigation/throw path that never reached the EditorWaitTimeout catch above carries no
          // diagnostics yet -- best-effort build it here if the page still exists (a ConfigSourceError, thrown
          // before any page exists, never does; its own branch below returns before this matters).
          let diagnostics = err && err.diagnostics ? err.diagnostics : null;
          if (!diagnostics && state.page) {
            const dsState = await readDsOpenState(state.page).catch(() => null);
            diagnostics = buildOpenDiagnostics({ dsState, phases, diag, wsEvidence: state.saveAck ? state.saveAck.evidence() : null });
          }
          await teardown();
          // a controlled config-source refusal (M11.2) keeps its product error class; the editor was never started
          if (err && err.name === 'ConfigSourceError') return { ok: false, code: err.code, detail: err.detail || err.code };
          // GitHub #77: the ready/error wait timed out -- err.message already names the DS's own code/description,
          // what onWarning/onInfo recorded, or 'no-ds-event' (config-host.cjs openWaitFailureDetail)
          if (err && err.name === 'EditorWaitTimeout') return { ok: false, detail: redact(err.message), diagnostics };
          return { ok: false, detail: redact(String(err && err.message || err)), diagnostics };
        }
      };
      // GH #431 U3 (the review decision #3): the SAME short-first-attempt, retry-once-on-exact-
      // no-ds-event wrapper xlsx-driver.cjs already has, shared via config-host.cjs's runOpenWithShortRetry --
      // safe to retry at all ONLY because an attempt that fails this way never dispatched anything to the DS.
      return runOpenWithShortRetry(attemptOpen, { shortOpenMs, timeoutMs });
    },

    async close() {
      // the observer and the forceSave operation window are kept until the END of the close
      const obs = state.page ? state.saveAck : null;
      const op = state.forceSaveOp;
      const pre = await settleSaveAck(obs, { timeoutMs: closeAckTimeoutMs, pollMs, wait: defaultWait, mutated: state.mutated, readCanSave });
      const mark = obs ? obs.mark() : null;
      let lifecycle = { ok: false, detail: 'no editor' };
      if (state.page) {
        lifecycle = await state.page.evaluate(async () => {
          const d = window.__docEditor;
          if (!d || typeof d.requestClose !== 'function') return { ok: false, detail: 'requestClose-unavailable' };
          try { const r = d.requestClose(); if (r && typeof r.then === 'function') await r; return { ok: true, detail: 'requestClose-called' }; }
          catch (err) { return { ok: false, detail: String(err) }; }
        }).catch(err => ({ ok: false, detail: String(err) }));
      }
      const torn = await teardown();
      await defaultWait(0); // deliver the websocket events queued during the teardown before the final verdict
      return closeResult(obs, { pre, mark, op, lifecycle, torn });
    },

    /**
     * release -- GH #100 U1/U3 (docx U1b, the #220-named blocking gap, mirroring xlsx-driver.cjs:1480-1495
     * method-for-method -- docx's own state shape (`state.saveAck`/`state.mutated`/`state.forceSaveOp`) is
     * ALREADY byte-identical to xlsx's for these three fields, so no adaptation of the save-ack pairing
     * itself was needed, only this wrapper): the CALL END of a session that STAYS open. close() minus its
     * two destructive steps -- the same bounded wait for the DS acknowledgement of the editor's last
     * saveChanges and the same re-evaluation of the forceSave confirmation, but NO requestClose and NO
     * teardown. `ok` means "the call ended with every change sent and acked"; a release that is not ok is a
     * failed call end, and the caller must close() the session instead of reusing it. close() itself is
     * untouched by this addition.
     */
    async release() {
      const obs = state.page ? state.saveAck : null;
      const op = state.forceSaveOp;
      const pre = await settleSaveAck(obs, { timeoutMs: closeAckTimeoutMs, pollMs, wait: defaultWait, mutated: state.mutated, readCanSave });
      const mark = obs ? obs.mark() : null;
      const live = await aliveNow();
      return closeResult(obs, { pre, mark, op, lifecycle: { ok: live, detail: live ? 'session-kept' : 'no live editor' }, torn: { ok: true, detail: 'kept' } });
    },

    /**
     * resetForNextCall -- GH #100 U1 (docx U1b): the per-call state a kept session must not carry into the
     * next call. `mutated` is "a write was attempted in this call" (a close/release needs an acked save from
     * there) and `forceSaveOp` is the last forceSave operation window; both belong to ONE call. The save
     * observer is NOT reset: its pairing is per DS socket and per send (the same reason xlsx-driver.cjs's
     * own resetForNextCall leaves it alone).
     */
    resetForNextCall() {
      state.mutated = false;
      state.forceSaveOp = null;
      return { ok: !!(state.page && state.frame) };
    },

    /**
     * health -- GH #100 U3 (docx U1b): what the call-start check of a KEPT session needs, in one read-only
     * call that never throws. `canSave` is null when it could not be read (never read as "nothing unsaved");
     * `ds.open` is an authenticated editor <-> DS socket that is still open; `anomalies` counts the
     * observer's anomalies since open -- the SAME `state.saveAck.evidence()` shape xlsx-driver.cjs's own
     * health() reads, since both drivers share save-ack.cjs unchanged.
     */
    async health() {
      const live = await aliveNow();
      const canSave = live ? await readCanSave() : null;
      const ev = state.saveAck ? state.saveAck.evidence() : null;
      const sockets = ev ? ev.dsSockets : [];
      return { alive: live, canSave, ds: { open: sockets.some(x => x.open && x.authed), sockets: sockets.length, busy: sockets.some(x => x.busy) }, anomalies: ev ? ev.anomalies.length : null };
    },

    /** documentKey -- GH #100 U3 (docx U1b): the DS document key of the config this session was OPENED
     * with (null when none). Compared in memory, never logged -- same discipline as xlsx-driver.cjs's own. */
    documentKey() {
      const k = state.config && state.config.document ? state.config.document.key : null;
      return typeof k === 'string' && k !== '' ? k : null;
    },

    async forceSave() {
      // GH #478b U7: readEditorState is OPTIONAL to confirmForceSave/awaitSaveAck (omitted = no
      // `editor` field on the precondition, same as before this unit).
      //
      // GH #478b U7 point 3 (owner GO, 2026-11-11 -- see direct-internal-rules.cjs's own
      // EDITOR_SESSION entry for the citation). The SAME nudge as xlsx-driver.cjs's own forceSave()
      // (that doc comment has the full story) -- a single-person session (canUnlockDocument
      // false) with autosave off (autoSaveGap 0) never calls asc_Save() on its own, so before
      // entering the precondition wait, if canSave is true, no save cycle has started yet
      // (saveLock.requested 0), and BOTH conditions hold (autoSaveGap 0 AND canUnlockDocument
      // false -- v3 fix: a v2 draft of this condition used OR, which fires on every
      // single-person write regardless of autoSaveGap, since canUnlockDocument is always false
      // in a solo session), nudge the editor's own internal asc_Save(true, true) once via a
      // direct frame.evaluate (never callCommand). Never writes the user/instance's own
      // autoSaveGap -- only reads it to decide.
      const canSaveBeforeNudge = await readCanSave();
      const saveLockBeforeNudge = state.saveAck ? state.saveAck.evidence().saveLock.requested : null;
      const editorBeforeNudge = await readEditorState().catch(() => null);
      let saveTriggered = false;
      let saveTriggerReason = null;
      if (canSaveBeforeNudge === true && saveLockBeforeNudge === 0 && editorBeforeNudge && editorBeforeNudge.ok
          && editorBeforeNudge.autoSaveGap === 0 && editorBeforeNudge.canUnlockDocument === false) {
        const nudge = await inEditor(() => {
          const e = window.editor || (window.Asc || {}).editor;
          if (!e || typeof e.asc_Save !== 'function') return { called: false, detail: 'asc_Save-not-a-function' };
          e.asc_Save(true, true);
          return { called: true };
        }).catch(err => ({ called: false, detail: String(err && err.message || err).slice(0, 120) }));
        saveTriggered = nudge.called === true;
        if (saveTriggered) saveTriggerReason = 'autosave-off-single-session';
      }
      const r = await confirmForceSave(state.page && state.saveAck, { readCanSave, readEditorState, mutated: state.mutated, pollMs, wait: defaultWait,
        ackTimeoutMs: forceSaveAckTimeoutMs, confirmTimeoutMs: forceSaveConfirmTimeoutMs,
        requestForceSave: () => inEditor(() => {
          const e = window.editor || (window.Asc || {}).editor;
          if (!e || typeof e.forceSave !== 'function') return { ok: false, detail: 'forceSave-unavailable' };
          return { ok: true, sent: e.forceSave() === true };
        }) });
      if (r.forceSave && r.forceSave.op) state.forceSaveOp = r.forceSave.op; // re-evaluated at close
      return { ...r, saveTriggered, saveTriggerReason };
    },

    async canSave() {
      return canSaveNow();
    },

    /** READ-REWRITES-STORED U6: asc_undoAllChanges() on the editor (shared helper above). Only called by the read tool, only when the editor was clean BEFORE the read. */
    async undoAllChanges() {
      return undoAllNow();
    },

    /** request.includeSectionVariantState (default true): false = the B21 internal getters are not called at all. */
    /** request.numberingFormat (default false): true = also read each listed paragraph's own-level format through the
     * PUBLIC ApiNumbering.ToJSON() (W-07 set_numbering); off by default, so every other read stays Bridge-only. */
    /** request.includeComments (default false, GH #269b): true = also read the main document's comments through the PUBLIC doc.GetAllComments() (read_comments only). */
    /** request.includeCoreProperties (default false, GH #429): true = also read docProps/core.xml through the PUBLIC doc.GetCore() (set_core_properties classify/verify + read_core_properties only). */
    /** request.includeTableDimensions (default false, GH #450 U2): true = also read every table's row heights / cell widths / grid / layout (set_table_dimensions classify/verify only; touches the internal table surface, so it is opt-in). */
    /** request.styleNames (W-10): names for the additional, name-targeted style read (buildTargetedStyleQuery). */
    async readLive(_handle, request = {}) {
      // GH #416 U2: Node-side wall-clock timing around each EXISTING await, additive on the
      // returned payload only (payload.readLiveTiming) -- no DS script changes, no change to what
      // is requested or returned semantically. normalizeInventory() (adapters/docx/inventory.cjs)
      // reads payload.html/.document/.paragraphs by name and ignores unknown keys, so this rides
      // along unread by every existing caller.
      // READ-REWRITES-STORED U7: LIVE the undo run AFTER readOnce's whole run (GetFileHTML + script + package read) came too late -- the autosave had already sent the change. With request.guardDirty the
      // guard runs HERE, in the same session, DIRECTLY after the property script: canSave BEFORE (clean?), canSave after the script, and ONLY a clean-before + dirty-after read is undone and re-measured. The result rides on the payload
      // as `readGuard` (a NAMED record, never a guess; absent unless requested).
      const guard = request.guardDirty === true ? { before: await readCanSave() } : null;
      const tHtml0 = Date.now();
      const html = await inEditor(() => { const e = window.editor || (window.Asc || {}).editor; return String(e.pluginMethod_GetFileHTML() || ''); });
      const htmlMs = Date.now() - tHtml0;
      if (!html.trim()) return { ok: false, detail: 'empty live projection' };
      const queryOpts = { ...sectionVariantQuery(request, state.runtimeId), ...documentProtectionQuery(request, state.runtimeId), ...noteNumberingQuery(request, state.runtimeId), numberingFormat: request.numberingFormat === true, includeComments: request.includeComments === true, includeCoreProperties: request.includeCoreProperties === true, includeTableDimensions: request.includeTableDimensions === true };
      const sliced = paragraphTagsOf(html) >= PROPERTY_SLICE_MIN_PARAGRAPH_TAGS;
      const tProps0 = Date.now();
      const props = sliced ? await slicedPropertyRead(runInEditor, queryOpts) : await runInEditor(propertyQuery(queryOpts));
      const propertyQueryMs = Date.now() - tProps0;
      if (guard) {
        guard.afterScript = await readCanSave();
        if (guard.before === false && guard.afterScript === true) { guard.undo = await undoAllNow().catch(e => ({ ok: false, detail: String(e) })); guard.afterUndo = guard.undo && guard.undo.ok === true ? await readCanSave() : null; }
      }
      const tRich0 = Date.now();
      const { paragraphs, document, richUnobservable } = richOutcome(props);
      const richOutcomeMs = Date.now() - tRich0;
      const readLiveTiming = { htmlMs, propertyQueryMs, sliced, ...(sliced && typeof props.slices === 'number' ? { sliceCount: props.slices } : {}), richOutcomeMs };
      // GH #376: the SAME Node-side read XLSX's comment family uses (config-source.cjs's sessionUserOf,
      // the signed editorConfig.user) -- never a browser-side call, so it is free to attach here, gated
      // by the SAME includeComments flag every other comment field uses. 'UNOBSERVABLE:no-session-user'
      // (never a silent absence) when the config carries no reliable identity.
      if (request.includeComments === true && document) document.sessionUser = sessionUserOf(state.config) || 'UNOBSERVABLE:no-session-user';
      // W-10: doc.GetAllStyles() cannot see a freshly created style -- a SEPARATE,
      // name-targeted read (buildTargetedStyleQuery) covers exactly the names THIS call's
      // caller asked about, merged in by name (a targeted hit wins -- doc.GetStyle(name) is the
      // measured-reliable identity, GetAllStyles() is not). No-op if no names were requested.
      const styleNames = Array.isArray(request.styleNames) ? request.styleNames.filter(n => typeof n === 'string' && n) : [];
      if (styleNames.length && document) {
        const tStyle0 = Date.now();
        const targeted = await runInEditor(buildTargetedStyleQuery(styleNames));
        readLiveTiming.styleQueryMs = Date.now() - tStyle0;
        const byName = targeted.ok && targeted.result && typeof targeted.result === 'object' && !targeted.result.error ? targeted.result : {};
        document.styles = { ...(document.styles || {}), ...byName };
      }
      // GH #293 L7: the whole affected set of each requested list item, through the word /5 Bridge (unread off /5)
      const memberTexts = Array.isArray(request.numberingMembers) ? [...new Set(request.numberingMembers.filter(t => typeof t === 'string' && t))] : [];
      if (memberTexts.length && document) {
        const tMembers0 = Date.now();
        const m = await runInEditor(buildListMembersQuery(memberTexts));
        readLiveTiming.numberingMembersQueryMs = Date.now() - tMembers0;
        const got = m.ok && m.result && typeof m.result === 'object' && !m.result.error ? m.result : null;
        document.numberingMembers = Object.fromEntries(memberTexts.map(t => [t, got && got[t] && typeof got[t] === 'object' ? got[t] : { unread: got ? 'not-returned' : `query-failed:${(m && m.outcome) || 'unknown'}` }]));
      }
      const gate = internalGateOf(state.runtimeId);
      return { ok: true, authority: 'LIVE_READ', payload: { html, paragraphs, document, ...(richUnobservable ? { richUnobservable } : {}), ...(guard ? { readGuard: guard } : {}), readLiveTiming, runtime: { internalGate: gate, identity: state.runtimeId, cacheKey: state.cacheKey } } };
    },

    async dispatch(_handle, command) {
      // M8 runtime gate, second line: a command that names an internal dependency is refused on a runtime not verified
      // for it, before anything is sent (the adapter already refused it before the write)
      const refused = internalWriteRefusal(command, state.runtimeId);
      if (refused) return refused;
      if (!command || command.kind !== 'callCommand' || typeof command.body !== 'string') {
        state.mutated = true; // any write attempt: from here a close needs an observed, acked save
        return { ok: false, dispatched: false, detail: 'unsupported command kind' };
      }
      // GH #474 review fix: computed ONCE, BEFORE every meta-branch below --
      // including `publicReceipt` (see sessionAuthorPreludeOf's own header comment for why this
      // moved here). GH #376 (the SAME mechanism xlsx-driver.cjs's dispatch uses for GH #300 K2):
      // edit_comment/delete_comment (and now insert_text_tracked) get their author from the
      // SESSION (the signed editor config), never from the command; no reliable identity -> the
      // write is not dispatched, for ANY meta-branch that asked for it.
      let authorPrelude = '';
      if (command.meta && command.meta.sessionAuthor === true) {
        const authored = sessionAuthorPreludeOf(state.config);
        if (!authored.ok) return { ok: false, dispatched: false, outcome: authored.outcome };
        authorPrelude = authored.prelude;
      }
      if (command.meta && command.meta.bridgeNumberingRemove === true) { state.mutated = true; return b18DispatchResult(await runInEditor(b18BridgeWritePrelude() + command.body)); }
      // GH #292 S4 / GH #507 U19: the same receipt rule as B18 -- ok ONLY when the body returned { ok: true }.
      // A single modify_style command can SET one field (next/link) while CLEARING the other -- the combined
      // prelude includes the shared boilerplate exactly once (s4AndS19BridgeWritePrelude's own header comment).
      if (command.meta && (command.meta.bridgeStyleNextLink === true || command.meta.bridgeStyleNextLinkClear === true)) {
        state.mutated = true;
        const bothS4S19 = command.meta.bridgeStyleNextLink === true && command.meta.bridgeStyleNextLinkClear === true;
        const s4s19Prelude = bothS4S19 ? s4AndS19BridgeWritePrelude() : (command.meta.bridgeStyleNextLinkClear === true ? s19BridgeWritePrelude() : s4BridgeWritePrelude());
        return b18DispatchResult(await runInEditor(s4s19Prelude + command.body));
      }
      // GH #293 L7: the same receipt rule -- ok ONLY when the body returned { ok: true } (the detach receipt AND the level write)
      if (command.meta && command.meta.bridgeListDetach === true) { state.mutated = true; return b18DispatchResult(await runInEditor(l7BridgeWritePrelude() + command.body)); }
      // GH #378 U2b-2: the same receipt rule as B18/S4/L7 -- ok ONLY when the body returned { ok: true }
      if (command.meta && command.meta.bridgeHyperlinkRemove === true) { state.mutated = true; return b18DispatchResult(await runInEditor(gh378BridgeWritePrelude() + command.body)); }
      // GH #470: the same receipt rule -- ok ONLY when the body returned { ok: true }
      if (command.meta && command.meta.bridgeRevisionSingleWrite === true) { state.mutated = true; return b18DispatchResult(await runInEditor(gh470BridgeWritePrelude() + command.body)); }
      // GH #485 U3 Unit C: the same receipt rule -- ok ONLY when the body returned { ok: true }
      if (command.meta && command.meta.bridgeGroupChildImageResize === true) { state.mutated = true; return b18DispatchResult(await runInEditor(gh485U3ResizeBridgeWritePrelude() + command.body)); }
      // GH #485 U3 Unit C follow-up: the same receipt rule -- ok ONLY when the body returned { ok: true }
      if (command.meta && command.meta.bridgeGroupChildImageReplace === true) { state.mutated = true; return b18DispatchResult(await runInEditor(gh485U3ReplaceBridgeWritePrelude() + command.body)); }
      // GH #479 U11.2c-B: the tracked hyperlink removal -- the revision author identity (authorPrelude) is prepended like every tracked write; the same receipt rule -- ok ONLY when the body returned { ok: true }
      if (command.meta && command.meta.bridgeHyperlinkRemoveTracked === true) { state.mutated = true; return b18DispatchResult(await runInEditor(authorPrelude + gh479U112cbRemoveTrackedPrelude() + command.body)); }
      // GH #479 U11.2c-A: the tracked hyperlink ADD -- the same author prelude and receipt rule
      if (command.meta && command.meta.bridgeHyperlinkAddTracked === true) { state.mutated = true; return b18DispatchResult(await runInEditor(authorPrelude + gh479U112caAddTrackedPrelude() + command.body)); }
      // GH #481 U2: footnote/endnote numbering write -- a plain property mutation, not tracked content; no authorPrelude (the same shape group-child image resize/replace use, not the tracked-hyperlink pair's).
      if (command.meta && command.meta.bridgeNotesNumberingWrite === true) { state.mutated = true; return b18DispatchResult(await runInEditor(gh481NotesNumberingWritePrelude() + command.body)); }
      if (command.meta && command.meta.bridgeImageAltTitleWrite === true) { state.mutated = true; return b18DispatchResult(await runInEditor(gh488U2ImageAltTitleWritePrelude() + command.body)); }
      // GH #296: a public-API command that RETURNS a receipt (image delete / replace) -- ok ONLY
      // when the body returned { ok: true }. GH #474: authorPrelude is prepended here too now
      // (empty string when meta.sessionAuthor was not requested, so accept_all_changes/
      // reject_all_changes -- publicReceipt without sessionAuthor -- are byte-identical to before).
      if (command.meta && command.meta.publicReceipt === true) { state.mutated = true; return receiptDispatchResult(await runInEditor(authorPrelude + command.body)); }
      // GH #450 U2 (a)/(b) / GH #453 U2 / GH #443 U2: exact-height rows, grid-sync widths, chart
      // marker symbol/size AND shape line headEnd/tailEnd all go through the GENERIC path (never a
      // receipt branch) -- table-dimensions.cjs, chart-format.cjs and shape-edit.cjs each stay
      // "fire-and-forget, verify separately" for every call; only the Bridge-client PRELUDE(s) need
      // to be present so the body's own calls to __eoGh450TableExactHeightWrite /
      // __eoGh450TableGridSyncWrite / __eoGh453ChartSeriesMarkerWrite / __eoGh443U2LineEndsWrite /
      // __eoGh453BLineChartShowMarkerWrite are defined.
      // GH #450 U4: BRIDGE_WRITE_CLIENT_SRC is prepended EXACTLY ONCE here, ahead of
      // whichever of the three "client-only" blocks below a command actually needs -- never once
      // per flag, which is what produced the duplicate `const __eoBridgeWriteGate` SyntaxError when
      // a set_table_dimensions step set BOTH bridgeTableExactHeightWrite and bridgeTableGridSyncWrite
      // (see gh450TableExactHeightWriteClientOnly()'s own header for the full mechanism).
      const needsBridgeWriteClient = !!(command.meta && (command.meta.bridgeTableExactHeightWrite === true || command.meta.bridgeTableGridSyncWrite === true || command.meta.bridgeChartSeriesMarkerWrite === true || command.meta.bridgeLineEndsWrite === true || command.meta.bridgeLineChartShowMarkerWrite === true || command.meta.bridgeChartAxisScaleWrite === true || command.meta.bridgeChartBarGapWrite === true || command.meta.bridgeTableRowCantSplitWrite === true || command.meta.bridgeSectionColumnsClearStaleWrite === true || command.meta.bridgePageNumberingWrite === true || command.meta.bridgeTextboxAutofitWrite === true || command.meta.bridgeChartDataWrite === true));
      const prelude = (command.meta && command.meta.bridgeSectionVariantRead === true ? b21BridgeReadPrelude() : '')
        + (needsBridgeWriteClient ? BRIDGE_WRITE_CLIENT_SRC : '')
        + (command.meta && command.meta.bridgeTableExactHeightWrite === true ? gh450TableExactHeightWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeTableGridSyncWrite === true ? gh450TableGridSyncWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeChartSeriesMarkerWrite === true ? gh453ChartSeriesMarkerWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeLineEndsWrite === true ? gh443U2LineEndsWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeLineChartShowMarkerWrite === true ? gh453BLineChartShowMarkerWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeChartAxisScaleWrite === true ? gh453CChartAxisScaleWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeChartBarGapWrite === true ? gh453CChartBarGapWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeTableRowCantSplitWrite === true ? gh466TableRowCantSplitWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeSectionColumnsClearStaleWrite === true ? gh466SectionColumnsClearStaleWriteClientOnly() : '')
        + (command.meta && command.meta.bridgePageNumberingWrite === true ? gh424PageNumberingWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeFieldSpansRead === true ? gh422FieldSpansReadPrelude() : '')
        + (command.meta && command.meta.bridgeTextboxAutofitWrite === true ? gh441Af2TextboxAutofitWriteClientOnly() : '')
        + (command.meta && command.meta.bridgeChartDataWrite === true ? gh453DChartDataWriteClientOnly() : '')
        + authorPrelude;
      const r = await runInEditor(prelude + command.body);
      // GH #359 (1) 1/2, generalized (core mutationCertainty): a family/action in
      // NO_WRITE_REASON_FAMILIES names every guard that fires BEFORE its first mutating engine
      // call -- a dispatch that never wrote does not need a save-ack at close. Every other
      // command on this generic path (an unlisted family/action, or a write that got past the
      // named no-write guards -- including a post-AddText rollback branch, which already
      // mutated the live document before failing) keeps the unconditional mutated=true this
      // driver always set for every dispatch attempt.
      const noWriteReasonsForThisCommand = command.meta ? NO_WRITE_REASON_FAMILIES.get(`${command.meta.family}:${command.meta.action}`) : null;
      const lifted = liftNoWriteReason(noWriteReasonsForThisCommand, r.result);
      const rewroteNothing = !!noWriteReasonsForThisCommand && r.ok === true && lifted.listed;
      if (!rewroteNothing) state.mutated = true;
      // GH #359 (1) 1/2 review feedback (point 1), generalized: the named reason must reach
      // dispatchEvidence, or a LIVE run cannot tell which guard fired. Scoped to the SAME
      // listed family/actions above -- an unlisted family's own `r.result` is not a public
      // reason vocabulary and is not exposed here.
      const reason = lifted.reason;
      // GH #434 v4 (the review's own LIVE finding), same mechanism as GH #433 U2 v3's
      // xlsx-driver.cjs plainDispatchResult() fix: families/table-row.cjs's commandBody names
      // every exit with its own `stage` ({ ok: false, stage, ... }, its documented, stable
      // contract), but nothing on this generic path lifted that name to this object's OWN top
      // level before -- and write-tools.cjs's failureOf() reads uncertainty.dispatchEvidence.stage
      // directly, at the top, not one level down. Additive and scoped the same way `reason` above
      // is scoped: only the one family whose shape this is, never a blanket pass-through of every
      // family's own `r.result`.
      // GH #466 U1-G12: the clearStale Bridge call's own TRACE (called / applied | alreadyClear | a named refusal), lifted from the command's return value -- scoped to the ONE flagged pageSetup command, sanitised to primitives, never a pass-through of a family's result
      const cs = command.meta && command.meta.bridgeSectionColumnsClearStaleWrite === true && r.result && typeof r.result === 'object' && r.result.clearStale && typeof r.result.clearStale === 'object' ? r.result.clearStale : null;
      const clearStaleTrace = cs ? { ok: cs.ok === true, ...(cs.alreadyClear === true ? { alreadyClear: true } : {}), ...(typeof cs.stage === 'string' ? { stage: cs.stage.slice(0, 40) } : {}), ...(typeof cs.reason === 'string' ? { reason: cs.reason.slice(0, 120) } : {}), ...(typeof cs.mutation === 'string' ? { mutation: cs.mutation.slice(0, 20) } : {}) } : null;
      // GH #424 WRITE: the pageNumbering Bridge call's own TRACE (applied | a named refusal), lifted from the command's return value the SAME way GH #466 U1-G12's clearStale trace above does -- scoped to the ONE flagged pageSetup command, sanitised to primitives, never a pass-through of a family's result
      const pn = command.meta && command.meta.bridgePageNumberingWrite === true && r.result && typeof r.result === 'object' && r.result.pageNumbering && typeof r.result.pageNumbering === 'object' ? r.result.pageNumbering : null;
      const pageNumberingTrace = pn ? { ok: pn.ok === true, ...(Array.isArray(pn.applied) ? { applied: pn.applied.filter(x => typeof x === 'string').slice(0, 8) } : {}), ...(typeof pn.stage === 'string' ? { stage: pn.stage.slice(0, 40) } : {}), ...(typeof pn.reason === 'string' ? { reason: pn.reason.slice(0, 120) } : {}), ...(typeof pn.mutation === 'string' ? { mutation: pn.mutation.slice(0, 20) } : {}) } : null;
      const isTableRow = command.meta && command.meta.family === 'table' && command.meta.action === 'row';
      const rowStage = isTableRow && r.result && typeof r.result === 'object' && r.result.ok === false && typeof r.result.stage === 'string' && r.result.stage !== '' ? r.result.stage : null;
      const showMarker = showMarkerLiftOf(command, r.result);
      const scaleGap = chartScaleGapLiftOf(command, r.result);
      return { ok: r.ok === true, dispatched: true, outcome: r.outcome, error: r.error || null, reason, ...(lifted.detail ? { reasonDetail: lifted.detail } : {}), ...(rowStage ? { stage: rowStage } : {}), ...(clearStaleTrace ? { clearStale: clearStaleTrace } : {}), ...(pageNumberingTrace ? { pageNumbering: pageNumberingTrace } : {}), ...(showMarker ? { showMarker } : {}), ...scaleGap };
    },

    // GH #480 U4b kor4 (LIVE finding): `handle` -- not this
    // driver's own `state` -- is the source of the CURRENT task's fileId. core/session/handle.cjs's
    // `readPackage(handle, request)` already hands it in; `state.fileId` (kor2/kor3's own attempt,
    // set only inside open()) was WRONG on the warm-reuse path (core/session/open.cjs's
    // reuseSession() never calls open() again on a kept driver -- it builds a FRESH SessionHandle
    // with the new task's fileId, but the DRIVER's own open()-time state is never touched), which is
    // exactly the LIVE failure zero measured: enrichmentState FAILED, detail "package HTTP 403"
    // (the document.url fallback ran because the broker branch's fileId check saw null).
    async readPackage(handle) {
      // GH #480 U4b kor2/kor3 (review point 4): prefer the SAME broker
      // transport the read side (read-tools.cjs corePropertiesSource) and the write-tool's own
      // prewrite census (docx-write-tools.cjs countDocxPrewriteCensusWithPackage) already use --
      // the document.url fetch below has never been LIVE-proven on this write-session path. It
      // stays as the legacy fallback for test/harness driver construction that never had a broker
      // source, and is unreachable on any product path (server-tools.cjs always supplies one).
      const fileId = handle && handle.fileId != null ? handle.fileId : null;
      if (corePropertiesSource && fileId != null) {
        try {
          const pkg = await corePropertiesSource.readPackage(fileId);
          if (pkg && pkg.ok === true && pkg.bytes) return pkg;
          return { ok: false, detail: `broker: package read failed (${(pkg && pkg.detail) || 'unknown'})` };
        } catch (err) {
          return { ok: false, detail: `broker: readPackage threw (${err.message})` };
        }
      }
      // GH #480 U4b kor4 (review point 6): name WHICH transport ran and WHY, so a LIVE run (or
      // this unit's own receipt) can tell a missing-broker config apart from a missing-fileId bug
      // without re-deriving it from this file's own source.
      const fallbackReason = !corePropertiesSource ? 'no corePropertiesSource' : 'no fileId on the handle';
      const docUrl = state.config && state.config.document && state.config.document.url;
      if (!docUrl) return { ok: false, detail: `document.url-fallback (${fallbackReason}): no document url in the editor config` };
      const r = await fetch(docUrl);
      if (!r.ok) return { ok: false, detail: `document.url-fallback (${fallbackReason}): package HTTP ${r.status}` };
      return { ok: true, bytes: Buffer.from(await r.arrayBuffer()) };
    },
  };
}

module.exports = { liftNoWriteReason, createEuroOfficeDocxDriver, inflateCellFormats, inflateTableDimensions, PROPERTY_QUERY, propertyQuery, slicedPropertyRead, paragraphTagsOf, PROPERTY_SLICE_BUDGET_MS, PROPERTY_SLICE_MIN_PARAGRAPH_TAGS, richOutcome, inflateNestedTables, inflateTabsJson, inflateParaRunsJson, buildTargetedStyleQuery, DOCX_SAVE_BOUNDS, internalGateOf, internalWriteRefusal, gh422FieldSpansReadPrelude,
  B18_BRIDGE_WRITE_RUNTIMES, B21_BRIDGE_READ_RUNTIMES, S4_BRIDGE_WRITE_RUNTIMES, L7_BRIDGE_RUNTIMES, GH378_BRIDGE_RUNTIMES, GH486_U2B_NOTE_SAFE_REMOVE_RUNTIMES, GH486_U2A_FIELD_REMOVE_RUNTIMES, DOCUMENT_PROTECTION_BRIDGE_RUNTIMES, GH485_U3_GROUP_CHILD_IMAGE_RESIZE_RUNTIMES, GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIMES, b18BridgeWritePrelude, b18DispatchResult, b21BridgeReadPrelude, s4BridgeWritePrelude, s19BridgeWritePrelude, s4AndS19BridgeWritePrelude, S19_BRIDGE_WRITE_RUNTIMES, receiptDispatchResult,
  l7BridgeWritePrelude, gh378BridgeWritePrelude, gh470BridgeWritePrelude, gh485U3ResizeBridgeWritePrelude, gh485U3ReplaceBridgeWritePrelude, gh479U112cbRemoveTrackedPrelude, gh479U112caAddTrackedPrelude, buildListMembersQuery, sessionUserOf, sessionAuthorPreludeOf, closeBrowser,
  gh450TableExactHeightWriteClientOnly, gh450TableGridSyncWriteClientOnly, gh453ChartSeriesMarkerWriteClientOnly, gh443U2LineEndsWriteClientOnly, gh466TableRowCantSplitWriteClientOnly, gh466SectionColumnsClearStaleWriteClientOnly, gh424PageNumberingWriteClientOnly, showMarkerLiftOf, gh453CChartAxisScaleWriteClientOnly, gh453CChartBarGapWriteClientOnly, chartScaleGapLiftOf, GH453_C_AXISSCALE_WRITE_RUNTIMES, GH453_C_BARGAP_WRITE_RUNTIMES, gh441Af2TextboxAutofitWriteClientOnly, gh453DChartDataWriteClientOnly, GH453_D_CHARTDATA_WRITE_RUNTIMES };
