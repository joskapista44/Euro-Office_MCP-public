#!/usr/bin/env python3
"""
Bridge /11, capabilities (a)+(b)+(c)+(d) (parent GH #370; owner GO the owner owner channel,
"b) A" -- #450's exact row height and tblGrid sync go into a NEW word Bridge capability, direct
internal engine calls FORBIDDEN in product code): OFFLINE build of the euro-office-bridge-word-v1
patchVersion /11 CANDIDATE, adding FOUR new capabilities to the /10 block:

  docx.table.row.exactHeight.write/v1    (kind WRITE, mutation TARGETED)
  docx.table.grid.sync.write/v1           (kind WRITE, mutation TARGETED)
  docx.image.docPr.altTitle.write/v1      (kind WRITE, mutation TARGETED)
  docx.chart.series.marker.write/v1       (kind WRITE, mutation TARGETED)

GH488 U1b (a maintainer's #ref kérése): (c) image alt/title (GH #426) and (d) chart marker symbol+size
(GH #453) join this SAME revision now, exactly as this file's own prior docstring predicted --
their internal reachability was PROBE-ONLY (test/live/docx-gh488-bridge11-alttitle-chartmarker-
internal-write-probe.live.cjs, v1..v7) and is now MEASURED, LIVE, a maintainer's own #ref/#ref:

  (c) IMAGE docPr alt/title. The RAW image -> parent -> docPr chain (the SAME PARENT_NAMES/
      DOCPR_NAMES candidate lists `findImageDocPrChain` already measured: Parent/parent/
      DrawingBase/GraphicObj/GraphicFrame/ParaDrawing, then docPr/DocPr/cNvPr/CNvPr/NvPr) exposes
      `setDescr`/`setTitle` as own-named proto methods on the docPr object -- LIVE #ref: both
      called, canSave true, and on REOPEN the stored `wp:docPr` descr/title BOTH matched the
      written values (PERSISTED). This is the path a maintainer's own closing line names as "Bridge /11
      (c) BELSO utja". Readback uses the PUBLIC `ApiDrawing.ToJSON(false, false)` projection
      (`.docPr.descr` / `.docPr.title`) -- the SAME public surface `docx-images-read.cjs` (the
      read_images driver) already trusts, never a second private path, matching the readback
      convention (a) and (b) above already established.

  (d) CHART series marker symbol+size. The series' own `marker` object (named-candidate
      `marker`/`Marker`/`mkr`, else a shape-scan -- `findMarkerObject`'s own measured mechanism)
      exposes `setSymbol`/`setSize`, called on a `createDuplicate()`'d copy (falling back to the
      SAME object in place if no duplicate method exists) then applied via the series' own
      `setMarker`/`SetMarker` -- LIVE #ref/#ref: this is the ONLY internal path that persisted
      `size` at all, and (v7, #ref) persisted `symbol` too ONCE the engine's OWN enum value was
      passed instead of the OOXML string ('triangle' as a STRING did not persist; the numeric
      enum did). The enum table below (`EO_CHART_MARKER_SYMBOL_ENUM`) is the EXACT, NAMED mapping
      a maintainer's own LIVE namespace scan returned (`AscFormat.SYMBOL_*`), never guessed; a name not in
      this table is refused (`unsupported-symbol-name`), never silently coerced. Readback is the
      IN-SESSION raw `.symbol`/`.size` own-property (no public ToJSON was ever measured on the
      series/marker object -- `matchNamesWith`'s own scoped scan never found one, and this script
      does not build against an unmeasured surface) -- it proves the WRITE took effect in this
      session, not that it SURVIVES a reopen; the OOXML-name persistence is the caller's own
      save+reopen round to confirm, the SAME division of responsibility (a)/(b) above already use.

The /10 block (rev10c-candidate's own output) is the INPUT here, sha+size pinned; this script only
ADDS the four capabilities to it by exact substitutions (anchors asserted to occur exactly once
each) and never touches the rev10c-candidate files. Deterministic: same input -> same output sha.

What the two capabilities are (the MEASURED technique, GH #450 U1/U1b, LIVE prod DS /7, a maintainer's own
review comments #ref/#ref/#ref/#ref -- cited, not re-derived):

  (a) EXACT ROW HEIGHT. The PUBLIC `ApiTableRow.SetHeight('exact', twips)` writes NOTHING to the
      stored `<w:trHeight>` (its own documented hRule set is "auto"|"atLeast" only -- "exact" is not
      a value this public path accepts in practice, confirmed LIVE). The engine's OWN internal row
      object (`row.Row`, the SAME reachability GH #450's own probe already measured) exposes a
      height setter taking MILLIMETRES and a numeric rule code -- LIVE-confirmed that rule code `2`
      (a LITERAL, never `Asc.linerule_Exact`: that enum member was ALSO tried and measured to store
      the value WITHOUT the `hRule` attribute at all, i.e. silently as "atLeast", not "exact") is the
      one that lands `hRule="exact"`. The exact JS METHOD NAME on that raw row object was not
      disambiguated between `Set_Height` and `SetHeight` by the LIVE report's own prose (both were
      offered to the SAME `tryCall` helper in the probe, and the probe's own result field names
      which one actually resolved -- not reproduced verbatim here since the raw JSON evidence file
      itself was not available to this authoring session) -- so this handler tries BOTH, in that
      order, using whichever one is a function on the raw object (the SAME defensive, typeof-guarded
      style the probe itself used, and the SAME style `docx.notes.numbering.write/v1`'s own
      `eoNoteNumRawImplOf` helper already established in this file for an analogous "candidate name,
      not a single guess" situation).
      Readback uses the PUBLIC `row.ToJSON().trHeight` shape -- a maintainer's own #ref/#ref LIVE finding
      confirms this is reliable and matches the stored XML exactly (`{"trHeight":{"val":600,
      "hRule":"exact"}}`), so the Bridge handler re-reads through the SAME public surface the
      product's own driver already trusts, never a second private path.

  (b) TBLGRID / TCW SYNC. The public per-cell `ApiTableCell.SetWidth('twips', n)` writes the cell's
      own `<w:tcW>` but does NOT reconcile `<w:tblGrid>`'s `<w:gridCol>` entries -- LIVE-confirmed:
      with a `tblLayout` of `fixed`, the RENDERER follows `tblGrid`, so writing only `tcW` can leave
      the on-screen column widths unaffected by the write. The engine's OWN internal table object
      (`table.Table`, the SAME reachability GH #450's own probe already measured) exposes
      `SetTableGrid(widthsInMm)` -- LIVE-confirmed the winning name (NOT `Set_TableGrid`, which the
      probe also offered and which did not persist), working in EITHER call order relative to the
      per-cell `SetWidth` calls. This handler calls it AFTER the caller's own per-cell width writes
      (never before: writing the grid alone, with no matching `tcW`, would desynchronize the two in
      the other direction) -- the caller (Bridge consumer, GH #450 U2's product-side family code) is
      responsible for writing `tcW` via the EXISTING public path first; this capability's own job is
      ONLY the grid-reconciliation step the public API has no setter for.
      Readback uses the public `table.ToJSON().tblGrid` shape -- a maintainer's own #ref LIVE finding
      confirms this key exists and is reachable publicly, so again the Bridge handler re-reads
      through the public surface, never a second private path.

Both capabilities address their target table the SAME way the ALREADY-LANDED `docx.table.
effectiveGrid.read/v1` capability does (source-read, this file's own /10 block, cited not
re-derived): `{table: <0-based doc.GetAllTables() index>}` -- never a paragraph/ordinal locator,
since a table (unlike a paragraph-hosted drawing) has no ambiguous multi-match concern at this
addressing granularity and the existing read capability already established the convention.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE round (a disposable the production host
window, per the owner's "the the production host-en a meres szabad" standing rule) is the acceptance gate before
any patchVersion bump ships, the SAME gate every prior word-Bridge revision in this directory went
through first.

Usage:
  build-rev11.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V10C_FILE = HERE.parent / "rev10c-candidate" / "bridge-block.js"
V10C_FILE_SHA = "f3f4824804d7c3befa3aca732a83551184fb46433481d605905d125c87184754"
V10C_FILE_SIZE = 93814


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix build-rev10c.py's own atomic_write_bytes already carries, reused verbatim: a concurrent
    reader must never observe a partial/empty file mid-write."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


ROW_REASONS = "bad-args, document-unavailable, table-not-found, row-not-found, internal-missing, write-threw, readback-mismatch"
GRID_REASONS = "bad-args, document-unavailable, table-not-found, column-count-mismatch, internal-missing, write-threw, readback-mismatch"

ROW_ENTRY = (
    '{ id: "docx.table.row.exactHeight.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one table row, addressed {table: 0-based doc.GetAllTables() index, row: 0-based GetRow() index}, args.heightTwips a positive integer -- writes an EXACT row height (<w:trHeight w:hRule=\\"exact\\" w:val>), which the public ApiTableRow.SetHeight(\\"exact\\", twips) does NOT persist (GH #450 U1 LIVE: no trHeight written at all). '
    'The internal row object own height setter is called with the value in MILLIMETRES and the MEASURED literal rule code 2 (NOT Asc.linerule_Exact, which stores the value WITHOUT hRule, i.e. as atLeast -- GH #450 U1b LIVE). '
    'Readback via the SAME public row.ToJSON().trHeight the product driver already trusts (val/hRule); refuses readback-mismatch if either does not match the request. '
    'Named limits, refused: a table/row index out of range (table-not-found/row-not-found); the internal row object or its height setter absent (internal-missing); a thrown write (write-threw). reasons: ' + ROW_REASONS + ' (GH #450 word /11)" }, '
)

GRID_ENTRY = (
    '{ id: "docx.table.grid.sync.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one table, addressed {table: 0-based doc.GetAllTables() index}, args.columnWidthsTwips an array of positive integers, one per table column (its length MUST equal the table own CURRENT grid length, read fresh at call time, never assumed from a caller-supplied count) -- writes <w:tblGrid>/<w:gridCol> to the given widths, which NO public setter reaches (ApiTableCell.SetWidth only ever writes the per-cell <w:tcW>, never reconciling tblGrid -- GH #450 U1 LIVE: with tblLayout=fixed the renderer follows tblGrid, so a tcW-only write can leave the on-screen columns unchanged). '
    'Call this AFTER the caller own per-cell tcW writes (the existing public path) -- this capability only reconciles the grid, it never writes tcW itself and does not validate that tcW and the new grid agree (that is the caller own responsibility). '
    'The internal table object own grid setter is called with the widths converted to MILLIMETRES (GH #450 U1b LIVE: the measured winning name, working in either call order relative to the per-cell writes). '
    'Readback via the SAME public table.ToJSON().tblGrid the product driver already trusts; refuses readback-mismatch if the stored widths (converted back to twips, +-1 twip tolerance, the SAME mm<->twips rounding every prior /10 table measurement already uses) do not match the request. '
    'Named limits, refused: a table index out of range (table-not-found); a columnWidthsTwips length not matching the table own current grid length (column-count-mismatch); the internal table object or its grid setter absent (internal-missing); a thrown write (write-threw). reasons: ' + GRID_REASONS + ' (GH #450 word /11)" }, '
)

HELPER = (
    'function eoTableRawRowOf(apiTable, rowIndex) { '
    'var row; try { row = apiTable.GetRow(rowIndex); } catch (e) { return null; } '
    'return row || null; '
    '} '
    'function eoTableMmToTw(mm) { return Math.round(mm * 1440 / 25.4); } '
    'function eoTableTwToMm(tw) { return tw * 25.4 / 1440; } '
    # GH488 U12a (zero LIVE finding Re #ref): the SAME diagnosis the MCP-side dimGridOf() now
    # carries (docx-driver.cjs) for an OBJECT-shaped public tblGrid entry -- its OWN JSON.stringify
    # (bounded) of the first element, PUBLIC ToJSON() only, no named field read or trusted here.
    # Lets a single grid-sync round show the public shape alongside the internal TableGrid this
    # capability already verifies against, without a second live window.
    'function eoPublicGridFirstDetail(apiTable) { '
    'try { '
    'var pj = JSON.parse(apiTable.ToJSON()); '
    'var pg = pj && pj.tblGrid; '
    'if (!Array.isArray(pg) || pg.length === 0) return null; '
    'var p0 = pg[0]; '
    'var s; try { s = JSON.stringify(p0); } catch (e2) { s = "unstringifiable"; } '
    'return typeof p0 + ":" + (typeof s === "string" ? s.slice(0, 120) : "unstringifiable"); '
    '} catch (e) { return null; } '
    '} '
    'function eoTableRowExactHeightWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.table === "number" && Number.isInteger(args.table) && args.table >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.row === "number" && Number.isInteger(args.row) && args.row >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.heightTwips === "number" && Number.isInteger(args.heightTwips) && args.heightTwips > 0)) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllTables !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var tables; try { tables = doc.GetAllTables() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(tables) || !tables[args.table]) return { ok: false, reason: "table-not-found" }; '
    'var apiTable = tables[args.table]; '
    'var apiRow = eoTableRawRowOf(apiTable, args.row); '
    'if (!apiRow) return { ok: false, reason: "row-not-found" }; '
    'var raw; try { raw = apiRow.Row; } catch (e) { raw = null; } '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    'var setterName = typeof raw.Set_Height === "function" ? "Set_Height" : (typeof raw.SetHeight === "function" ? "SetHeight" : null); '
    'if (!setterName) return { ok: false, reason: "internal-missing" }; '
    'var mm = eoTableTwToMm(args.heightTwips); '
    'try { raw[setterName](mm, 2); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    # GH488 U7b (zero LIVE finding Re #ref): the U7 three-root ToJSON hypothesis is DISPROVEN LIVE
    # -- on the real /11, apiRow.ToJSON() parses cleanly but carries trHeight on NONE of the three
    # roots, while the SAME Set_Height(mm,2)-then-read sequence, measured by the tabledim harness's
    # OWN ROUND0 probe in the SAME LIVE session, reads back through raw.Row.Pr.Height ({Value,
    # HRule}) correctly. raw.Pr.Height is now the PRIMARY source; ToJSON (the same three-root
    # unwrap U7 added) is kept only as a SECONDARY fallback, and a failure of BOTH now carries full
    # diagnostics (no secret -- a type tag, a value prefix, and key names only) so a future window
    # never needs a THIRD blind guess.
    'var prHeight = null; try { prHeight = raw.Pr && raw.Pr.Height; } catch (e) { prHeight = null; } '
    'var prStoredTw = (prHeight && typeof prHeight.Value === "number") ? Math.round(prHeight.Value * 1440 / 25.4) : null; '
    'if (prHeight && prHeight.HRule === 2 && prStoredTw !== null && Math.abs(prStoredTw - args.heightTwips) <= 1) { '
    'return { ok: true, value: { applied: ["table-row-exact-height-set"], heightTwips: args.heightTwips } }; '
    '} '
    'var rawToJson = null; var toJsonErr = null; '
    'try { rawToJson = apiRow.ToJSON(); } catch (e) { toJsonErr = String(e).slice(0, 200); } '
    'var json = null; if (rawToJson !== null) { try { json = JSON.parse(rawToJson); } catch (e) { toJsonErr = toJsonErr || String(e).slice(0, 200); } } '
    'var __eoBox = null; '
    'if (json && json.trHeight !== undefined) __eoBox = json; '
    'else if (json && json.trPr && typeof json.trPr === "object") __eoBox = json.trPr; '
    'else if (json && json.pr && typeof json.pr === "object") __eoBox = json.pr; '
    'var tr = __eoBox ? __eoBox.trHeight : null; '
    'var secStoredTw = tr ? eoTableMmToTw(Number(tr.val)) : null; '
    'if (tr && tr.hRule === "exact" && secStoredTw !== null && Math.abs(secStoredTw - args.heightTwips) <= 1) { '
    'return { ok: true, value: { applied: ["table-row-exact-height-set"], heightTwips: args.heightTwips } }; '
    '} '
    'return { ok: false, reason: "readback-mismatch", observed: { '
    'hRule: tr ? tr.hRule : null, val: tr ? tr.val : null, storedTw: secStoredTw, '
    'prHeight: prHeight ? { Value: prHeight.Value, HRule: prHeight.HRule } : null, prStoredTw: prStoredTw, '
    'toJsonError: toJsonErr, toJsonType: typeof rawToJson, '
    'toJsonPrefix: typeof rawToJson === "string" ? rawToJson.slice(0, 600) : null, '
    'jsonKeys: json && typeof json === "object" ? Object.keys(json) : null, '
    '} }; '
    '} '
    'function eoTableGridSyncWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.table === "number" && Number.isInteger(args.table) && args.table >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (!Array.isArray(args.columnWidthsTwips) || args.columnWidthsTwips.length === 0) return { ok: false, reason: "bad-args" }; '
    'for (var wi = 0; wi < args.columnWidthsTwips.length; wi += 1) { '
    'var wv = args.columnWidthsTwips[wi]; '
    'if (!(typeof wv === "number" && Number.isInteger(wv) && wv > 0)) return { ok: false, reason: "bad-args" }; '
    '} '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllTables !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var tables; try { tables = doc.GetAllTables() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(tables) || !tables[args.table]) return { ok: false, reason: "table-not-found" }; '
    'var apiTable = tables[args.table]; '
    'var raw; try { raw = apiTable.Table; } catch (e) { raw = null; } '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    'var currentGrid; try { currentGrid = raw.TableGrid; } catch (e) { currentGrid = null; } '
    'if (!Array.isArray(currentGrid) || currentGrid.length !== args.columnWidthsTwips.length) return { ok: false, reason: "column-count-mismatch" }; '
    'if (typeof raw.SetTableGrid !== "function") return { ok: false, reason: "internal-missing" }; '
    'var widthsMm = args.columnWidthsTwips.map(eoTableTwToMm); '
    'try { raw.SetTableGrid(widthsMm); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    # GH488 U6 (zero kiosztas, Re #ref/#ref, item 2 diagnostics): the SAME observed-shape
    # carried on readback-mismatch as the row writer above.
    # GH488 U12 (zero LIVE finding Re #ref/#ref): the readback used to re-read via the
    # PUBLIC apiTable.ToJSON().tblGrid -- on the real word /11 that key's own entries are OBJECTS,
    # so Number(stored[si]) is NaN, and Math.abs(NaN - x) > 1 is ALWAYS false (a NaN comparison),
    # which made the readback check never fire at all: ok:true, with nothing actually verified.
    # Fixed at the SOURCE instead: re-read the SAME internal raw.TableGrid the write itself just
    # used (never the public ToJSON projection for this one capability's own readback), and
    # explicitly reject a non-finite entry (NaN/Infinity) as readback-mismatch rather than letting
    # a NaN comparison silently pass.
    'var stored; try { stored = raw.TableGrid; } catch (e) { stored = null; } '
    # GH488 U12a (zero LIVE finding Re #ref): the public shape, alongside the internal
    # TableGrid readback below, on every path this capability can return -- never a second window.
    'var publicGridFirst = eoPublicGridFirstDetail(apiTable); '
    'if (!Array.isArray(stored) || stored.length !== args.columnWidthsTwips.length) return { ok: false, reason: "readback-mismatch", observed: { tblGrid: Array.isArray(stored) ? stored : null, storedTw: null, publicGridFirst: publicGridFirst } }; '
    'for (var si = 0; si < stored.length; si += 1) { '
    'var rawMm = stored[si]; '
    'var storedTw = (typeof rawMm === "number") ? eoTableMmToTw(rawMm) : NaN; '
    'if (!Number.isFinite(storedTw) || Math.abs(storedTw - args.columnWidthsTwips[si]) > 1) return { ok: false, reason: "readback-mismatch", observed: { tblGrid: stored, storedTw: stored.map(function (x) { return typeof x === "number" && Number.isFinite(x) ? eoTableMmToTw(x) : null; }), mismatchIndex: si, publicGridFirst: publicGridFirst } }; '
    '} '
    'return { ok: true, value: { applied: ["table-grid-synced"], columnWidthsTwips: args.columnWidthsTwips, publicGridFirst: publicGridFirst } }; '
    '} '
)

IMAGE_REASONS = "bad-args, document-unavailable, image-not-found, docpr-chain-not-found, internal-missing, write-threw, readback-mismatch"
MARKER_REASONS = "bad-args, document-unavailable, chart-not-found, series-not-found, marker-not-found, unsupported-symbol-name, internal-missing, write-threw, readback-mismatch"

IMAGE_ENTRY = (
    '{ id: "docx.image.docPr.altTitle.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one image own docPr alt/title, addressed {image: 0-based doc.GetAllImages() index -- the SAME index the docx_read read_images capability already uses}, args.alt and/or args.title (at least one required, each a string, empty string allowed) -- writes the image docPr.descr/docPr.title via the RAW image -> parent -> docPr chain (the SAME PARENT_NAMES/DOCPR_NAMES candidate order this file own eoImageDocPrChainOf helper uses, measured by GH #488 U1 v5/v6: Parent/parent/DrawingBase/GraphicObj/GraphicFrame/ParaDrawing, then docPr/DocPr/cNvPr/CNvPr/NvPr), which the PUBLIC ApiDrawing has no setter for (GH #488 U1 v6 LIVE: setDescr+setTitle on this chain object, canSave true, and on reopen the stored wp:docPr descr/title both matched -- PERSISTED). '
    'Readback via the SAME public ApiDrawing.ToJSON(false, false).docPr the read_images driver (docx-images-read.cjs) already trusts; refuses readback-mismatch if either written field does not match. '
    'Named limits, refused: an image index out of range (image-not-found); no raw image object reachable (internal-missing); no docPr chain found on the raw object (docpr-chain-not-found); a thrown write (write-threw). reasons: ' + IMAGE_REASONS + ' (GH #426, GH #488 U1 word /11)" }, '
)

MARKER_ENTRY = (
    '{ id: "docx.chart.series.marker.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one chart series own marker, addressed {chart: 0-based doc.GetAllCharts() index, series: 0-based series-array index on that chart (named chain chart->plotArea->charts[0]->series, GH #488 U1 v4 walkChartSeriesChain)}, args.symbolName and/or args.sizePt (at least one required) -- writes the series marker via a createDuplicate() copy of the marker object (falling back to the same object in place when no duplicate method exists) + setSymbol/setSize, applied back via the series own setMarker/SetMarker -- the ONLY internal path MEASURED to persist either field; the public API has no marker setter at all. '
    'args.symbolName is a NAME from a FIXED, MEASURED table (circle, dash, diamond, dot, none, picture, plus, square, star, triangle, x -- AscFormat.SYMBOL_* own values, zero own LIVE global-namespace scan, GH #488 U1 v7); a name not in this table is refused (unsupported-symbol-name), never guessed or coerced -- passing the OOXML STRING value directly to setSymbol does NOT persist (GH #488 U1 v6 LIVE: canSave true, stored c:symbol came back NULL), only the matching enum NUMBER does (GH #488 U1 v7 LIVE: stored c:symbol read back as the correct name). args.sizePt is an integer 2..72 (the ST_MarkerSize schema range; GH #488 U1 v6 LIVE confirmed setSize(9) persists as c:size val=9 through this SAME call path). '
    'Readback is the IN-SESSION raw marker own .symbol/.size property immediately after the write -- no public ToJSON was ever measured on the series/marker object (GH #488 U1 v1-v7 own introspection), so this only proves the write took effect in THIS session, never that it survives a reopen; the caller own save+reopen round is what confirms persistence, the same division of responsibility docx.table.row.exactHeight.write/v1 and docx.table.grid.sync.write/v1 above already use. '
    'Named limits, refused: a chart/series index out of range (chart-not-found/series-not-found); no marker object found on the series (marker-not-found); a symbolName not in the fixed table (unsupported-symbol-name); no raw object/setter reachable (internal-missing); a thrown write (write-threw). reasons: ' + MARKER_REASONS + ' (GH #453, GH #488 U1 word /11)" }, '
)

IMAGE_HELPER = (
    'function eoImageRawImplOf(apiImage) { '
    'if (!apiImage) return null; '
    'if (typeof apiImage.private_GetImpl === "function") { try { var r = apiImage.private_GetImpl(); if (r) return r; } catch (e) { /* fall through */ } } '
    'var fallbackProps = ["Drawing", "Internal", "GraphicObj"]; '
    'for (var fi = 0; fi < fallbackProps.length; fi += 1) { if (apiImage[fallbackProps[fi]]) return apiImage[fallbackProps[fi]]; } '
    'return null; '
    '} '
    'function eoImageDocPrChainOf(raw) { '
    'if (!raw || typeof raw !== "object") return null; '
    'var PARENT_NAMES = ["Parent", "parent", "DrawingBase", "GraphicObj", "GraphicFrame", "ParaDrawing"]; '
    'var parent = null; '
    'for (var pi = 0; pi < PARENT_NAMES.length; pi += 1) { '
    'var pv; try { pv = raw[PARENT_NAMES[pi]]; } catch (e) { continue; } '
    'if (pv && typeof pv === "object" && !Array.isArray(pv)) { parent = pv; break; } '
    '} '
    'if (!parent) return null; '
    'var DOCPR_NAMES = ["docPr", "DocPr", "cNvPr", "CNvPr", "NvPr"]; '
    'for (var di = 0; di < DOCPR_NAMES.length; di += 1) { '
    'var dv; try { dv = parent[DOCPR_NAMES[di]]; } catch (e) { continue; } '
    'if (dv && typeof dv === "object" && !Array.isArray(dv)) return dv; '
    '} '
    'return null; '
    '} '
    'function eoImageDocPrAltTitleWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.image === "number" && Number.isInteger(args.image) && args.image >= 0)) return { ok: false, reason: "bad-args" }; '
    'var hasAlt = typeof args.alt === "string"; '
    'var hasTitle = typeof args.title === "string"; '
    'if (!hasAlt && !hasTitle) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllImages !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var images; try { images = doc.GetAllImages() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(images) || !images[args.image]) return { ok: false, reason: "image-not-found" }; '
    'var apiImage = images[args.image]; '
    'var raw = eoImageRawImplOf(apiImage); '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    'var docPr = eoImageDocPrChainOf(raw); '
    'if (!docPr) return { ok: false, reason: "docpr-chain-not-found" }; '
    'if (hasAlt) { '
    'if (typeof docPr.setDescr !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { docPr.setDescr(args.alt); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    '} '
    'if (hasTitle) { '
    'if (typeof docPr.setTitle !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { docPr.setTitle(args.title); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    '} '
    'var json; try { json = JSON.parse(apiImage.ToJSON(false, false)); } catch (e) { return { ok: false, reason: "readback-mismatch", error: String(e).slice(0, 200) }; } '
    'var dp = json && json.docPr; '
    'if (!dp) return { ok: false, reason: "readback-mismatch" }; '
    'if (hasAlt && dp.descr !== args.alt) return { ok: false, reason: "readback-mismatch" }; '
    'if (hasTitle && dp.title !== args.title) return { ok: false, reason: "readback-mismatch" }; '
    'var applied = []; '
    'if (hasAlt) applied.push("image-docpr-alt-set"); '
    'if (hasTitle) applied.push("image-docpr-title-set"); '
    'return { ok: true, value: { applied: applied, alt: hasAlt ? args.alt : null, title: hasTitle ? args.title : null } }; '
    '} '
)

MARKER_HELPER = (
    'var EO_CHART_MARKER_SYMBOL_ENUM = { circle: 0, dash: 1, diamond: 2, dot: 3, none: 4, picture: 5, plus: 6, square: 7, star: 8, triangle: 9, x: 10 }; '
    'function eoChartRawImplOf(apiChart) { '
    'if (!apiChart) return null; '
    'if (typeof apiChart.private_GetImpl === "function") { try { var r = apiChart.private_GetImpl(); if (r) return r; } catch (e) { /* fall through */ } } '
    'var fallbackProps = ["Chart", "Internal", "GraphicObj"]; '
    'for (var fi = 0; fi < fallbackProps.length; fi += 1) { if (apiChart[fallbackProps[fi]]) return apiChart[fallbackProps[fi]]; } '
    'return null; '
    '} '
    'function eoChartSeriesArrayOf(chartRaw) { '
    'if (!chartRaw) return null; '
    'var c; try { c = chartRaw.chart; } catch (e) { return null; } '
    'if (!c) return null; '
    'var plotArea; try { plotArea = c.plotArea; } catch (e) { return null; } '
    'if (!plotArea) return null; '
    'var charts; try { charts = plotArea.charts; } catch (e) { return null; } '
    'if (!Array.isArray(charts) || !charts[0]) return null; '
    'var series; try { series = charts[0].series; } catch (e) { return null; } '
    'return Array.isArray(series) ? series : null; '
    '} '
    'function eoChartMarkerObjectOf(seriesEl) { '
    'if (!seriesEl || typeof seriesEl !== "object") return null; '
    'var NAMED = ["marker", "Marker", "mkr"]; '
    'for (var ni = 0; ni < NAMED.length; ni += 1) { '
    'var v; try { v = seriesEl[NAMED[ni]]; } catch (e) { continue; } '
    'if (v && typeof v === "object" && !Array.isArray(v)) return v; '
    '} '
    'return null; '
    '} '
    'function eoChartSeriesMarkerWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.chart === "number" && Number.isInteger(args.chart) && args.chart >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.series === "number" && Number.isInteger(args.series) && args.series >= 0)) return { ok: false, reason: "bad-args" }; '
    'var hasSymbol = typeof args.symbolName === "string"; '
    'var hasSize = typeof args.sizePt === "number"; '
    'if (!hasSymbol && !hasSize) return { ok: false, reason: "bad-args" }; '
    'if (hasSize && !(Number.isInteger(args.sizePt) && args.sizePt >= 2 && args.sizePt <= 72)) return { ok: false, reason: "bad-args" }; '
    'var symbolEnum = null; '
    'if (hasSymbol) { '
    'if (!Object.prototype.hasOwnProperty.call(EO_CHART_MARKER_SYMBOL_ENUM, args.symbolName)) return { ok: false, reason: "unsupported-symbol-name" }; '
    'symbolEnum = EO_CHART_MARKER_SYMBOL_ENUM[args.symbolName]; '
    '} '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllCharts !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var charts; try { charts = doc.GetAllCharts() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(charts) || !charts[args.chart]) return { ok: false, reason: "chart-not-found" }; '
    'var chartRaw = eoChartRawImplOf(charts[args.chart]); '
    'if (!chartRaw) return { ok: false, reason: "internal-missing" }; '
    'var seriesArray = eoChartSeriesArrayOf(chartRaw); '
    'if (!seriesArray || !seriesArray[args.series]) return { ok: false, reason: "series-not-found" }; '
    'var series = seriesArray[args.series]; '
    'var markerRaw = eoChartMarkerObjectOf(series); '
    'if (!markerRaw) return { ok: false, reason: "marker-not-found" }; '
    'var hasDuplicate = typeof markerRaw.createDuplicate === "function"; '
    'var newMarker = null; '
    'if (hasDuplicate) { try { newMarker = markerRaw.createDuplicate(); } catch (e) { newMarker = null; } } '
    'if (!newMarker) newMarker = markerRaw; '
    'if (hasSymbol) { '
    'if (typeof newMarker.setSymbol !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { newMarker.setSymbol(symbolEnum); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    '} '
    'if (hasSize) { '
    'if (typeof newMarker.setSize !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { newMarker.setSize(args.sizePt); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    '} '
    'var setMarkerName = typeof series.setMarker === "function" ? "setMarker" : (typeof series.SetMarker === "function" ? "SetMarker" : null); '
    'if (!setMarkerName) return { ok: false, reason: "internal-missing" }; '
    'try { series[setMarkerName](newMarker); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'if (hasSymbol) { '
    'var symbolAfter; try { symbolAfter = newMarker.symbol; } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'if (symbolAfter !== symbolEnum) return { ok: false, reason: "readback-mismatch" }; '
    '} '
    'if (hasSize) { '
    'var sizeAfter; try { sizeAfter = newMarker.size; } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'if (sizeAfter !== args.sizePt) return { ok: false, reason: "readback-mismatch" }; '
    '} '
    'var applied = []; '
    'if (hasSymbol) applied.push("chart-series-marker-symbol-set"); '
    'if (hasSize) applied.push("chart-series-marker-size-set"); '
    'return { ok: true, value: { applied: applied, symbolName: hasSymbol ? args.symbolName : null, symbolEnum: hasSymbol ? symbolEnum : null, sizePt: hasSize ? args.sizePt : null } }; '
    '} '
)

IMPL = (
    '"docx.table.row.exactHeight.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "table" && keys[i] !== "row" && keys[i] !== "heightTwips") return { ok: false, reason: "unsupported-property" }; } '
    'return eoTableRowExactHeightWrite(args); '
    '}, '
    '"docx.table.grid.sync.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "table" && keys[i] !== "columnWidthsTwips") return { ok: false, reason: "unsupported-property" }; } '
    'return eoTableGridSyncWrite(args); '
    '}, '
    '"docx.image.docPr.altTitle.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "image" && keys[i] !== "alt" && keys[i] !== "title") return { ok: false, reason: "unsupported-property" }; } '
    'return eoImageDocPrAltTitleWrite(args); '
    '}, '
    '"docx.chart.series.marker.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "chart" && keys[i] !== "series" && keys[i] !== "symbolName" && keys[i] !== "sizePt") return { ok: false, reason: "unsupported-property" }; } '
    'return eoChartSeriesMarkerWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /10 block
SUBS = [
    ('(GH #481 U2b, word /10)" }, ], };', '(GH #481 U2b, word /10)" }, ' + ROW_ENTRY + GRID_ENTRY + IMAGE_ENTRY + MARKER_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + IMAGE_HELPER + MARKER_HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
]
MARKERS = [
    '"docx.table.row.exactHeight.write/v1": function', 'function eoTableRowExactHeightWrite(',
    '"docx.table.grid.sync.write/v1": function', 'function eoTableGridSyncWrite(',
    '"docx.image.docPr.altTitle.write/v1": function', 'function eoImageDocPrAltTitleWrite(',
    '"docx.chart.series.marker.write/v1": function', 'function eoChartSeriesMarkerWrite(',
]


def build_block():
    raw = V10C_FILE.read_bytes()
    if sha(raw) != V10C_FILE_SHA or len(raw) != V10C_FILE_SIZE:
        sys.exit(f"REFUSE: /10 block file sha {sha(raw)} / size {len(raw)} != pinned ({V10C_FILE_SHA} / {V10C_FILE_SIZE}); NO OUTPUT")
    v10c = raw.decode("utf-8").rstrip()
    t = v10c
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /11 marker already present in the /10 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/10', 'euro-office-bridge-word-v1/9.3.5.0/11', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v10c.encode("utf-8"), t.encode("utf-8")


def main():
    v10c, v11 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v11)
    atomic_write_bytes(HERE / "old.txt", v10c)
    atomic_write_bytes(HERE / "new.txt", v11)
    print('{"v10c_block_sha": "%s", "v10c_block_size": %d, "v11_block_sha": "%s", "v11_block_size": %d}' % (sha(v10c), len(v10c), sha(v11), len(v11)))


if __name__ == "__main__":
    main()
