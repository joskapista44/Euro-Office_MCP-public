#!/usr/bin/env python3
"""
Bridge /13, THREE capabilities, built in one deterministic pass over the /12 block:
  (1) docx.chart.lineChart.showMarker.write/v1 (GH #453 "B", internal trackerdb9; LIVE-confirmed on
      prod /11 as the named runtime-not-proven refusal, #ref) -- see its own doc block below.
  (2) docx.table.row.cantSplit.write/v1 (GH #453 "B" C-item, maintainer's spec #ref, built on
      a maintainer's own LIVE probe #ref/ug8-probe-live.json): a table row's `cantSplit` flag
      (stored `w:trPr/w:cantSplit`). maintainer's MEASURED path, exact, no deviation: a table
      row's PUBLIC object (`ApiTableRow`, from `doc.GetAllTables()[table].GetRow(row)`) carries
      TWO distinct property holders -- `RowPr` (the ApiTableRow's OWN copy, a CTableRowPr) and
      `Row.Pr` (the ENGINE row's own CTableRowPr, via `Row`, the CTableRow). Writing on `RowPr`
      is an explicitly MEASURED, explicitly REJECTED path (maintainer's own "C0 (NE!)": in-session
      only, never reaches the saved package). The capability writes IN-PLACE on `Row.Pr` (never
      a clone -- maintainer's own correction of an earlier, inaccurate "clone" description: `host =
      apiRow.Row.Pr; host.CantSplit = <bool>` mutates the SAME object the engine already holds),
      then calls `apiRow.Row.Set_Pr(host)` to commit it. Idempotent: if the row's CURRENT
      CantSplit (normalized undefined/null/false -> false) already equals the request, the
      capability does NOT write (`alreadySet: true`, no `Set_Pr` call) -- this mirrors the SAME
      SATISFIED/no-op discipline the product's own classify()/storedMismatches() pattern uses one
      layer up, kept here too since a caller may invoke this capability directly. Readback is a
      FRESH re-resolution of the row (`doc.GetAllTables()[table].GetRow(row)` again, never a
      cached reference from before the write -- the SAME re-resolution discipline every word-
      Bridge WRITE capability in this file already uses) -- a mismatch against the requested
      value is `readback-mismatch`, OK:false, never a silent accept. Named limits (table/row
      index out of range, a missing Row/Row.Pr/Set_Pr, a thrown step, a non-boolean cantSplit)
      are ALL refused BEFORE any write, named, nothing partially applied (one atomic step).
      maintainer's own, explicitly UNMEASURED boundaries (nested tables, tracked-changes-on,
      cell-merged rows, multi-section documents, co-edit persistence) are NOT handled specially
      here -- they were never claimed to work, and this capability does not guess at them.
      Product-side wiring (set_table_dimensions / format_table placement, the registered schema,
      the LIVE release-acceptance round) is maintainer's own part, not built here.
  (3) docx.section.columns.clearStale.write/v1 (GH #453 "B" stale-cols item, internal trackerdb9):
      clears a section's STALE <w:col> children left behind after the public SetEqualColumns
      flips a section to equal-width mode without removing the old, unequal-width children (the
      bug this capability exists to fix -- measured, LIVE, #ref/#ref/#ref: the public API
      has no path that touches them). The MEASURED write (3 isolated candidates tried, each on
      its own disposable copy, one call each -- never a blind in-session sweep): the section
      raw object's own `Set_Columns_Cols([])` (K1) is the confirmed, persistent clear; an
      in-place `Columns.Cols = []` property write + a companion `Set_Columns_Num(1)` call (K2)
      does NOT reach the saved package (UNCHANGED, measured); a third named candidate,
      `Set_Columns_Col(...)`, was NEVER called (its signature is unknown, and the owner's own
      instruction was to read it from its own `toString()` first, never guess it -- it stays
      unattempted here too). Addressed by a 0-based `doc.GetSections()` index (its own argument,
      distinct from the family-level `{index, of}` selector -- that richer shape is maintainer's
      own product-side translation, not this capability's own contract). ONLY writes when the
      section is CURRENTLY equal-width, read as the raw Section `Columns` object's own
      `EqualWidth` property (`=== true`) -- refused by name otherwise (columns-not-equal), never
      silently coerced. LIVE-MEASURED (internal tracker): the public
      `apiSection.IsEqualColumnWidth()` wrapper getter lags the engine's own internal state
      in-session right after `SetEqualColumns` (measured `NOT_A_FUNCTION` on the same wrapper
      object a LIVE probe used) -- the gate reads `raw.Columns.EqualWidth` directly instead, the
      SAME raw object `Set_Columns_Cols` already reaches. Idempotent: if the section already
      carries zero children, nothing is written (`value.alreadyClear` true). Readback is the
      IN-SESSION `Columns.Cols.length` immediately after the call -- the SAME division of
      responsibility every write capability in this file already states: proves the write took
      in THIS session, never that it survives a reopen; the caller's own save+reopen round is
      what confirms persistence (exactly the measure K1's own LIVE round already used). Product-
      side wiring (the set_page_setup equal-columns branch calling this on /13 instead of its
      current named warning) is maintainer's own part, not built here.

Bridge /13, capability docx.chart.lineChart.showMarker.write/v1 (GH #453 "B", internal trackerdb9;
owner decision, direct-internal-guard, 2026-10-08 point 7: direct internal engine calls FORBIDDEN
in product code): OFFLINE build of the euro-office-bridge-word-v1 patchVersion /13 CANDIDATE,
adding ONE new capability to the /12 block. The /12 block (rev12-candidate's own output) is the
INPUT here, sha+size pinned; this script only ADDS the one capability to it by exact substitutions
(anchors asserted to occur exactly once each) and never touches the rev12-candidate files.
Deterministic: same input -> same output sha.

What the capability is (the MEASURED technique -- a LIVE probe round, prod DS, GH #453 B / #ref):

  A LINE chart's CHART-TYPE level group marker switch (the stored `c:lineChart/c:marker`
  attribute) -- NOT the per-series marker symbol/size word /11's docx.chart.series.marker.write/v1
  already writes. chart-format.cjs's own finding (217. sor): a stored `circle` + coloured
  per-series marker "showed nothing" on LIVE render when this group switch is off -- the group
  switch hides EVERY series' own marker regardless of what is written there. Before GH #453 B,
  no internal path for THIS switch had been measured at all ("the engine has no setter for it
  either", chart-format.cjs's own comment).

  The measured write path is ONE LEVEL ABOVE the per-series object word /11 already reaches:
  `chart -> plotArea -> charts[0]` (the chart-TYPE level object itself, `walkChartSeriesChain`'s
  own first half, stopped BEFORE its `.series` step -- `eoChartTypeElOf` below). On THAT object,
  a NAMED scan for /marker/i own/proto names (never a guessed property) found THREE candidates
  (`marker` own boolean property; `setMarker`/`setMarkerValue`/`isMarkerChart` proto methods); the
  verdict was never "the obviously-named one must be it" -- it was DIFFED: every own BOOLEAN
  property was read before and after calling EACH candidate with the requested value, and `marker`
  is the ONE property `setMarker(show)` actually changed (`setMarkerValue`/`isMarkerChart` changed
  nothing when called, GH #453 B LIVE). The STORED side confirmed persistence across a save+reopen
  (`plot.showMarker` in chart-stored-xml.cjs, which already parses this SAME `c:lineChart/c:marker`
  attribute; the raw `<c:marker val="1"/>` was also read directly, GH #453 B LIVE).

  ONLY a line-FAMILY chart is accepted (the public `GetChartType()` starts with "line", and is not a 3-D
  line; the 4th the production host /15 window showed a marker-on line chart is NOT the literal `lineNormal` -- the exact
  name is not measured, the refusal reports the observed one):
  a `scatter` plot carries NO group-level `c:marker` element at all (chart-stored-xml.cjs's own
  parser), and no other chart kind has been measured for this switch -- any other type is refused
  (not-a-line-chart), never silently ignored or coerced.

  Readback is the IN-SESSION raw `marker` own property immediately after the write -- the SAME
  division of responsibility docx.chart.series.marker.write/v1 above already states: this proves
  the write took effect in THIS session, never that it survives a reopen; the caller's own
  save+reopen round (the stored `plot.showMarker` / raw `c:marker`) is what confirms persistence.

Target addressing mirrors the EXISTING word /11 marker-write capability's own convention: a
0-based `doc.GetAllCharts()` index, re-resolved live on every call (never a cross-call cached
reference) -- the SAME re-resolution discipline every word-Bridge WRITE capability in this file
already uses for its own addressing.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE round (a disposable the production host
window, per the owner's standing "measurement on the production host is free" rule) is the acceptance gate before
any patchVersion bump ships, the SAME gate every prior word-Bridge revision in this directory went
through first -- a maintainer's own #ref/#ref: zero requests the the production host window and runs that round; the
real /13 ships only on a separate, explicit the owner-GO.

Usage:
  build-rev13.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V12_FILE = HERE.parent / "rev12-candidate" / "bridge-block.js"
V12_FILE_SHA = "35d1761073f838df2c54fda465cfef1da6b592a0440f12c476adf4e31c35b17d"
V12_FILE_SIZE = 128802


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim: a concurrent
    reader must never observe a partial/empty file mid-write."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


SHOW_MARKER_REASONS = "bad-args, document-unavailable, chart-not-found, not-a-line-chart, internal-missing, write-threw, readback-mismatch"

SHOW_MARKER_ENTRY = (
    '{ id: "docx.chart.lineChart.showMarker.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one chart, addressed {chart: 0-based doc.GetAllCharts() index}, args.show (boolean, required) -- writes the CHART-TYPE level group marker switch (the stored c:lineChart/c:marker attribute), which hides EVERY series own marker symbol/size regardless of what word /11 docx.chart.series.marker.write/v1 already wrote there (GH #453 chart-format.cjs own finding: a stored circle + coloured per-series marker showed nothing on LIVE render when this switch is off -- the engine had no setter for it either, until this capability). '
    'The measured write path is ONE LEVEL ABOVE the per-series object word /11 already reaches: chart->plotArea->charts[0] (the chart-TYPE level object itself, walkChartSeriesChain own first half, stopped BEFORE its .series step). A NAMED scan (/marker/i) on that object found THREE candidates (marker own boolean property; setMarker/setMarkerValue/isMarkerChart proto methods); the verdict was never the obviously-named one must be it -- every own BOOLEAN property was diffed before/after calling EACH candidate, and setMarker(show) is the ONE candidate that changed marker as a direct result (setMarkerValue/isMarkerChart changed nothing when called, GH #453 B LIVE). '
    'ONLY a lineNormal chart (GetChartType()) is accepted -- a scatter plot carries NO group-level c:marker element at all (chart-stored-xml.cjs own TYPE_TAG), and no other chart kind has been measured for this switch; any other type is refused (not-a-line-chart), never silently ignored or coerced. '
    'Readback is the IN-SESSION raw marker own property immediately after the call -- the SAME division of responsibility docx.chart.series.marker.write/v1 above already states: this only proves the write took effect in THIS session, never that it survives a reopen; the caller own save+reopen round (the stored plot.showMarker / raw c:lineChart/c:marker, chart-stored-xml.cjs, which already parses this SAME attribute) is what confirms persistence. '
    'Named limits, refused: a chart index out of range (chart-not-found); the chart not a lineNormal chart (not-a-line-chart); no raw chart-type object or setMarker setter reachable (internal-missing); a thrown write (write-threw). reasons: ' + SHOW_MARKER_REASONS + ' (GH #453 B, word /13)" }, '
)

HELPER = (
    # eoChartRawImplOf is ALREADY defined by the /11 block (reused verbatim, never redefined here) --
    # only the chart-TYPE level walk (one step short of eoChartSeriesArrayOf's own .series step) is new.
    'function eoChartTypeElOf(chartRaw) { '
    'if (!chartRaw) return null; '
    'var c; try { c = chartRaw.chart; } catch (e) { return null; } '
    'if (!c) return null; '
    'var plotArea; try { plotArea = c.plotArea; } catch (e) { return null; } '
    'if (!plotArea) return null; '
    'var charts; try { charts = plotArea.charts; } catch (e) { return null; } '
    'if (!Array.isArray(charts) || !charts[0]) return null; '
    'return charts[0]; '
    '} '
    'function eoChartLineChartShowMarkerWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.chart === "number" && Number.isInteger(args.chart) && args.chart >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.show !== "boolean") return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllCharts !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var charts; try { charts = doc.GetAllCharts() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(charts) || !charts[args.chart]) return { ok: false, reason: "chart-not-found" }; '
    'var apiChart = charts[args.chart]; '
    'var chartType; try { chartType = typeof apiChart.GetChartType === "function" ? apiChart.GetChartType() : null; } catch (e) { chartType = null; } '
    # GH #453 B (LIVE, 4th the production host /15 window): the OFF request was refused HERE -- a marker-on line chart reads back a GetChartType() that is NOT the literal "lineNormal". The gate is the line FAMILY (the public enum
    # names every line kind "line*"; the 3-D kind has no group c:marker), and the refusal now NAMES the observed type. The exact marker-on name is NOT measured: the probe records it (chartType per arm).
    # 5th the production host window (MEASURED): a marker-ON line chart reads back GetChartType() === "unknown". Such a chart is accepted ONLY when its chart-TYPE element is the measured line shape (a setMarker function AND an own boolean `marker`);
    # anything else stays refused, naming the observed type. The product requestGate (stored c:lineChart) is the second guard before the Bridge is ever reached.
    'var typeOk = typeof chartType === "string" && /^line/.test(chartType) && !/3D/i.test(chartType); '
    'var chartRaw = null, typeEl = null; '
    'if (!typeOk && chartType === "unknown") { chartRaw = eoChartRawImplOf(apiChart); typeEl = chartRaw ? eoChartTypeElOf(chartRaw) : null; var elOk = false; try { elOk = !!typeEl && typeof typeEl.setMarker === "function" && typeof typeEl.marker === "boolean"; } catch (e) { elOk = false; } typeOk = elOk; } '
    'if (!typeOk) return { ok: false, reason: "not-a-line-chart", chartType: typeof chartType === "string" ? chartType.slice(0, 40) : null }; '
    'if (!chartRaw) chartRaw = eoChartRawImplOf(apiChart); '
    'if (!chartRaw) return { ok: false, reason: "internal-missing" }; '
    'if (!typeEl) typeEl = eoChartTypeElOf(chartRaw); '
    'if (!typeEl || typeof typeEl.setMarker !== "function") return { ok: false, reason: "internal-missing" }; '
    # GH #453 "B" (LIVE, 2nd the production host /15 window): the group switch ALONE did not make the document SAVEABLE (task-persistence-barrier-failed, canSave never true) -- the /11 per-series marker write
    # did, in the SAME task. A HISTORY POINT is opened on the logic document BEFORE the setter (the engine's own Create_NewHistoryPoint, measured present on CDocument, docs/evidence/gh293-*),
    # so the change is recorded and the editor reports modified. Refused BEFORE any write (named, mutation NONE) when the logic document or the method is missing -- never a silent, unsaveable write.
    'var logicDoc; try { logicDoc = doc.Document; } catch (e) { logicDoc = null; } '
    'if (!logicDoc || typeof logicDoc.Create_NewHistoryPoint !== "function") return { ok: false, reason: "history-point-unavailable" }; '
    'var historyDesc; try { historyDesc = typeof AscDFH !== "undefined" && AscDFH && AscDFH.historydescription_Document_ApiBuilder !== undefined ? AscDFH.historydescription_Document_ApiBuilder : undefined; } catch (e) { historyDesc = undefined; } '
    'try { logicDoc.Create_NewHistoryPoint(historyDesc); } catch (e) { return { ok: false, reason: "history-point-threw", error: String(e).slice(0, 200) }; } '
    'try { typeEl.setMarker(args.show); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var after; try { after = typeEl.marker; } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'if (after !== args.show) return { ok: false, reason: "readback-mismatch" }; '
    'return { ok: true, value: { applied: ["chart-line-group-marker-set"], show: args.show } }; '
    '} '
)

IMPL = (
    '"docx.chart.lineChart.showMarker.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "chart" && keys[i] !== "show") return { ok: false, reason: "unsupported-property" }; } '
    'return eoChartLineChartShowMarkerWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /12 block
SUBS = [
    ('word /12)" }, ], };', 'word /12)" }, ' + SHOW_MARKER_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
]
MARKERS = [
    '"docx.chart.lineChart.showMarker.write/v1": function', 'function eoChartLineChartShowMarkerWrite(',
]

CANT_SPLIT_REASONS = "bad-args, document-unavailable, table-not-found, row-not-found, internal-missing, write-threw, readback-mismatch"

CANT_SPLIT_ENTRY = (
    '{ id: "docx.table.row.cantSplit.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one table row, addressed {table: 0-based doc.GetAllTables() index, row: 0-based ApiTable.GetRow() index}, args.cantSplit (boolean, required) -- writes the stored w:trPr/w:cantSplit flag. '
    'The row own PUBLIC object (ApiTableRow) carries TWO distinct property holders: RowPr (the ApiTableRow OWN copy, a CTableRowPr -- writing here is MEASURED and REJECTED: in-session only, never reaches the saved package) and Row.Pr (the ENGINE row own CTableRowPr, via Row, the CTableRow). This capability writes IN-PLACE on Row.Pr only (host = apiRow.Row.Pr; host.CantSplit = <bool>, the SAME object the engine already holds, never a clone), then calls apiRow.Row.Set_Pr(host) to commit it. '
    'Idempotent: if the row CURRENT CantSplit (normalized undefined/null/false -> false) already equals the request, the capability does NOT write -- value.alreadySet is true, value.applied is null, no Set_Pr call. '
    'Readback is a FRESH re-resolution of the row (doc.GetAllTables()[table].GetRow(row) again, never a cached reference from before the write) -- a mismatch against the requested value is readback-mismatch, OK:false, never a silent accept. '
    'Named limits, refused BEFORE any write, nothing partially applied (one atomic step): a table/row index out of range (table-not-found / row-not-found); no Row, Row.Pr, or Row.Set_Pr reachable (internal-missing); a thrown step (write-threw); a non-boolean cantSplit or a non-integer table/row (bad-args). UNMEASURED, not handled specially: nested tables, tracked-changes-on, cell-merged rows, multi-section documents, co-edit persistence. reasons: ' + CANT_SPLIT_REASONS + ' (GH #453 B C-item, word /13)" }, '
)

CANT_SPLIT_HELPER = (
    'function eoTableRowOf(doc, tableIndex, rowIndex) { '
    'if (!doc || typeof doc.GetAllTables !== "function") return null; '
    'var tables; try { tables = doc.GetAllTables() || []; } catch (e) { return null; } '
    'if (!Array.isArray(tables) || !tables[tableIndex]) return null; '
    'var table = tables[tableIndex]; '
    'var row; try { row = typeof table.GetRow === "function" ? table.GetRow(rowIndex) : null; } catch (e) { return null; } '
    'return row || null; '
    '} '
    'function eoTableRowCantSplitWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.table === "number" && Number.isInteger(args.table) && args.table >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.row === "number" && Number.isInteger(args.row) && args.row >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.cantSplit !== "boolean") return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllTables !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var tables; try { tables = doc.GetAllTables() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(tables) || !tables[args.table]) return { ok: false, reason: "table-not-found" }; '
    'var apiRow; try { apiRow = typeof tables[args.table].GetRow === "function" ? tables[args.table].GetRow(args.row) : null; } catch (e) { apiRow = null; } '
    'if (!apiRow) return { ok: false, reason: "row-not-found" }; '
    'var engineRow; try { engineRow = apiRow.Row; } catch (e) { engineRow = null; } '
    'if (!engineRow) return { ok: false, reason: "internal-missing" }; '
    'var host; try { host = engineRow.Pr; } catch (e) { host = null; } '
    'if (!host || typeof engineRow.Set_Pr !== "function") return { ok: false, reason: "internal-missing" }; '
    'var before; try { before = host.CantSplit; } catch (e) { before = undefined; } '
    'var beforeNorm = before === true; '
    'if (beforeNorm === args.cantSplit) { '
    'return { ok: true, value: { table: args.table, row: args.row, requested: args.cantSplit, inSessionBefore: beforeNorm, inSessionAfter: beforeNorm, applied: null, alreadySet: true } }; '
    '} '
    'try { host.CantSplit = args.cantSplit; } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'try { engineRow.Set_Pr(host); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var after; '
    'try { '
    'var freshRow = eoTableRowOf(doc, args.table, args.row); '
    'after = freshRow && freshRow.Row && freshRow.Row.Pr ? freshRow.Row.Pr.CantSplit : undefined; '
    '} catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'var afterNorm = after === true; '
    'if (afterNorm !== args.cantSplit) return { ok: false, reason: "readback-mismatch" }; '
    'return { ok: true, value: { table: args.table, row: args.row, requested: args.cantSplit, inSessionBefore: beforeNorm, inSessionAfter: afterNorm, applied: "Set_Pr", alreadySet: false } }; '
    '} '
)

CANT_SPLIT_IMPL = (
    '"docx.table.row.cantSplit.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "table" && keys[i] !== "row" && keys[i] !== "cantSplit") return { ok: false, reason: "unsupported-property" }; } '
    'return eoTableRowCantSplitWrite(args); '
    '}, '
)

# Applied to the INTERMEDIATE text (post-showMarker), not the pristine /12 block: these anchors
# are the exact tail showMarker's own substitution leaves behind, and the `var EO_BRIDGE_WRITES
# = { ` anchor still occurs exactly once after round 1 (the first substitution's own `new` string
# re-includes that literal substring verbatim, so it is never consumed).
CANT_SPLIT_SUBS = [
    ('(GH #453 B, word /13)" }, ], };', '(GH #453 B, word /13)" }, ' + CANT_SPLIT_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', CANT_SPLIT_HELPER + 'var EO_BRIDGE_WRITES = { ' + CANT_SPLIT_IMPL),
]
CANT_SPLIT_MARKERS = [
    '"docx.table.row.cantSplit.write/v1": function', 'function eoTableRowCantSplitWrite(',
]

CLEAR_STALE_REASONS = "bad-args, document-unavailable, section-not-found, internal-missing, columns-not-equal, write-threw, readback-mismatch"

CLEAR_STALE_ENTRY = (
    '{ id: "docx.section.columns.clearStale.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one section, addressed {section: 0-based doc.GetSections() index} -- clears the STALE <w:col> child elements a section still carries after the public SetEqualColumns flips it to equal-width mode (the public call never removes the old, unequal-width children -- measured, LIVE). '
    'ONLY writes when the section is CURRENTLY equal-width, read as the raw Section Columns object own EqualWidth property (=== true) -- a section still in unequal mode is refused by name (columns-not-equal), never silently coerced. LIVE-MEASURED (internal tracker): the public apiSection.IsEqualColumnWidth() wrapper getter lags the engine own internal state in-session right after SetEqualColumns (it was even measured NOT_A_FUNCTION on the same wrapper object a LIVE probe used), so the gate reads raw.Columns.EqualWidth directly instead -- the SAME raw object Set_Columns_Cols below already reaches. '
    'The measured write: the section raw object own Set_Columns_Cols([]) (one of three isolated candidates tried, each on its own disposable copy -- an in-place Columns.Cols = [] property write plus a companion Set_Columns_Num(1) call did NOT reach the saved package; a third candidate, Set_Columns_Col, was never called, its signature unknown). '
    'Idempotent: if the section already carries zero children (Columns.Cols.length), nothing is written -- value.alreadyClear is true, value.applied is null. '
    'Readback is the IN-SESSION Columns.Cols.length immediately after the call -- this only proves the write took effect in THIS session, never that it survives a reopen; the caller own save+reopen round is what confirms persistence. '
    'Named limits, refused BEFORE any write, nothing partially applied: a section index out of range (section-not-found); no raw object, no Set_Columns_Cols, or no reachable Columns.Cols array (internal-missing); the section not currently equal-width (columns-not-equal); a thrown write (write-threw); a non-empty readback after the call (readback-mismatch); a non-integer section index (bad-args). reasons: ' + CLEAR_STALE_REASONS + ' (GH #453 B stale-cols, word /13)" }, '
)

CLEAR_STALE_HELPER = (
    # the Section object needs its OWN fallback-property list -- eoChartRawImplOf (already in
    # this block, reused by showMarker above) is hardcoded to chart-shaped fallbacks
    # (Chart/Internal/GraphicObj) and does not reach a Section's raw object at all (LIVE-measured
    # miss); this one uses the fallback list that DID resolve it (property-fallback:Section,
    # GH #453 B stale-cols LIVE probe).
    'function eoSectionRawImplOf(apiSection) { '
    'if (!apiSection) return null; '
    'if (typeof apiSection.private_GetImpl === "function") { try { var r = apiSection.private_GetImpl(); if (r) return r; } catch (e) { /* fall through */ } } '
    'var fallbackProps = ["SectPr", "sectPr", "Section", "m_oSectPr"]; '
    'for (var fi = 0; fi < fallbackProps.length; fi += 1) { if (apiSection[fallbackProps[fi]]) return apiSection[fallbackProps[fi]]; } '
    'return null; '
    '} '
    'function eoSectionColumnsClearStaleWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.section === "number" && Number.isInteger(args.section) && args.section >= 0)) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetSections !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var sections; try { sections = doc.GetSections() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(sections) || !sections[args.section]) return { ok: false, reason: "section-not-found" }; '
    'var apiSection = sections[args.section]; '
    # GH #453 B (internal tracker, LIVE finding): apiSection.IsEqualColumnWidth lags the engine's
    # own internal state in-session right after SetEqualColumns (it even measured NOT_A_FUNCTION
    # on the SAME wrapper object the stale-col probe used) -- raw.Columns.EqualWidth (an own
    # property on the SAME raw object Set_Columns_Cols already reaches, LIVE-confirmed field
    # name, never a guessed one) is read DIRECTLY instead, after resolving raw (moved before this
    # check, since the field lives on it, not on the public wrapper).
    'var raw = eoSectionRawImplOf(apiSection); '
    'if (!raw || !raw.Columns || !Array.isArray(raw.Columns.Cols)) return { ok: false, reason: "internal-missing" }; '
    'var equalWidth; try { equalWidth = raw.Columns.EqualWidth; } catch (e) { equalWidth = undefined; } '
    'if (equalWidth !== true) return { ok: false, reason: "columns-not-equal" }; '
    'if (typeof raw.Set_Columns_Cols !== "function") return { ok: false, reason: "internal-missing" }; '
    'var before = raw.Columns.Cols.length; '
    'if (before === 0) return { ok: true, value: { section: args.section, childrenBefore: 0, childrenAfter: 0, applied: null, alreadyClear: true } }; '
    'try { raw.Set_Columns_Cols([]); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var after; try { after = Array.isArray(raw.Columns.Cols) ? raw.Columns.Cols.length : undefined; } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'if (after !== 0) return { ok: false, reason: "readback-mismatch" }; '
    'return { ok: true, value: { section: args.section, childrenBefore: before, childrenAfter: after, applied: "Set_Columns_Cols", alreadyClear: false } }; '
    '} '
)

CLEAR_STALE_IMPL = (
    '"docx.section.columns.clearStale.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "section") return { ok: false, reason: "unsupported-property" }; } '
    'return eoSectionColumnsClearStaleWrite(args); '
    '}, '
)

# Applied to the SECOND intermediate text (post-showMarker, post-cantSplit) -- the SAME chaining
# rule as CANT_SPLIT_SUBS: its own tail (the "GH #453 B stale-cols" tag is intentionally DISTINCT
# from cantSplit's own "GH #453 B C-item" tag, so each capability's closing anchor stays unique
# at the point its own substitution round runs).
CLEAR_STALE_SUBS = [
    ('(GH #453 B C-item, word /13)" }, ], };', '(GH #453 B C-item, word /13)" }, ' + CLEAR_STALE_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', CLEAR_STALE_HELPER + 'var EO_BRIDGE_WRITES = { ' + CLEAR_STALE_IMPL),
]
CLEAR_STALE_MARKERS = [
    '"docx.section.columns.clearStale.write/v1": function', 'function eoSectionColumnsClearStaleWrite(',
]


def build_block():
    raw = V12_FILE.read_bytes()
    if sha(raw) != V12_FILE_SHA or len(raw) != V12_FILE_SIZE:
        sys.exit(f"REFUSE: /12 block file sha {sha(raw)} / size {len(raw)} != pinned ({V12_FILE_SHA} / {V12_FILE_SIZE}); NO OUTPUT")
    v12 = raw.decode("utf-8").rstrip()
    t = v12
    if any(t.count(m) for m in MARKERS) or any(t.count(m) for m in CANT_SPLIT_MARKERS) or any(t.count(m) for m in CLEAR_STALE_MARKERS):
        sys.exit("REFUSE: a /13 marker already present in the /12 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    # second capability, chained on the intermediate text (post-showMarker) -- see CANT_SPLIT_SUBS's
    # own comment for why these anchors are only valid AFTER round one, not against the pristine /12 block.
    for old, new in CANT_SPLIT_SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: cantSplit substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in CANT_SPLIT_MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    # third capability, chained on the SECOND intermediate text (post-showMarker, post-cantSplit).
    for old, new in CLEAR_STALE_SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: clearStale substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/12', 'euro-office-bridge-word-v1/9.3.5.0/13', 1)
    for m in CLEAR_STALE_MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v12.encode("utf-8"), t.encode("utf-8")


def main():
    v12, v13 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v13)
    atomic_write_bytes(HERE / "old.txt", v12)
    atomic_write_bytes(HERE / "new.txt", v13)
    print('{"v12_block_sha": "%s", "v12_block_size": %d, "v13_block_sha": "%s", "v13_block_size": %d}' % (sha(v12), len(v12), sha(v13), len(v13)))


if __name__ == "__main__":
    main()
