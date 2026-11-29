#!/usr/bin/env python3
"""
Bridge /18, ONE capability, built in one deterministic pass over the /17 block (GH #453 "D" U2):
  docx.chart.data.write/v1  { chartIndex, series?: [{ index, values?: number[], name?: string }], categories?: string[] }

  MEASURED BASIS (GH #453 D technique probe, PROD DS, a maintainer's u453d-probe-live / -live2 / -live3.json; no guess):
    - P1: the PUBLIC ApiChart setters SetSeriaValues(values, series) / SetSeriaName(name, series) / SetCategoryName(name, category)
      write the chart CACHE only -- the embedded workbook cell stays (matchesCache MISMATCH, GH #453 U1 re-measured);
    - P4 route (c): AFTER such a setter, the chart-space (`chartRaw`, the SAME object eoChartRawImplOf already returns) answers
      getXLSXFromCache() (arity 0, a non-null object) and setXLSX(<that return>) (arity 1); neither threw, the document saved,
      and the SAVED package holds the cache AND the embedded workbook cell in agreement -- 6/6 STORED_CONSISTENT
      (column and line x value, category, name). ONE getXLSXFromCache / setXLSX PAIR follows ALL the setters of a call.
  TYPE GATE: the chart-type element constructor name (CBarChart | CLineChart) -- the SAME measured gate docx.chart.axisScale.write/v1
  uses; any other element is refused (not-a-bar-or-line-chart), the observed constructor named.
  LENGTH GATE (refuse, NEVER resize): the live counts are read from the chart's own ToJSON (the SAME measured read read_charts uses:
  graphic.chart.plotArea.charts[0].ser[i], tx / cat / val caches with ptCount): values.length must equal that series' point count,
  categories.length the category count (shared by every series -- unequal counts are categories-ambiguous), a series index must
  exist. The engine's resize behaviour is NOT measured and a data write must never change the shape of the data.
  History point before the first setter (the #453 B/C pattern). Every pre-write check runs BEFORE it -- each pre-write refusal is
  mutation NONE. Readback is the IN-SESSION ToJSON caches after the write (never a persistence proof: the caller's saved-package verify is).
  Receipt: { ok: true, value: { applied: ["values:0","name:0",...,"categories"], workbook: "rebuilt-from-cache" } } -- series ascending, values then name, then categories.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE with this handler. The LIVE round (a disposable the production host window) is the acceptance gate.

Usage:
  build-rev18.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V17_FILE = HERE.parent / "rev17-candidate" / "bridge-block.js"
V17_FILE_SHA = "a4df639cf06aac10e580281ce30c736fd30d7ff2734357fd688e31dd9dbbc77a"  # /17 rebuilt, enum-table fix
V17_FILE_SIZE = 173412


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


CHARTDATA_REASONS = "bad-args, document-unavailable, chart-not-found, not-a-bar-or-line-chart, internal-missing, series-not-found, length-mismatch, categories-ambiguous, history-point-unavailable, history-point-threw, write-threw, workbook-build-failed, readback-mismatch, unsupported-property"

CHARTDATA_ENTRY = (
    '{ id: "docx.chart.data.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one chart, addressed {chartIndex: 0-based doc.GetAllCharts() index}, and at least one of series [{index, values? (finite numbers), name? (single-line text)}] / categories (single-line texts) -- writes the chart cache through the public ApiChart setters (SetSeriaValues / SetSeriaName / SetCategoryName) and then rebuilds the EMBEDDED WORKBOOK from that cache with ONE chart-space getXLSXFromCache() / setXLSX(<its return>) pair, so the saved chart cache and the saved workbook cell agree. '
    'LIVE-MEASURED basis (GH #453 D technique probe, prod DS): the public setters alone write the cache only (the workbook cell stays); the getXLSXFromCache / setXLSX pair after them made the SAVED package consistent, 6/6, on a column AND a line chart. '
    'Type gate: the chart-type element constructor name (CBarChart | CLineChart). LENGTH gate, refuse never resize: values.length == the series point count, categories.length == the category count (read from the chart own ToJSON caches); a series index must exist. A history point is opened before the first setter. Readback is the IN-SESSION ToJSON cache, never a persistence proof. '
    'Named refusals: ' + CHARTDATA_REASONS + ' (GH #453 D, word /18)" }, '
)

# eoChartRawImplOf (word /11), eoChartTypeElOf (word /13), eoChartCtxOf / eoChartHistoryPoint / eoChartIsNum (word /16) are ALREADY in the /17 block -- reused verbatim, never redefined.
HELPER = (
    'function eoChartDataCounts(apiChart) { '
    'var j; try { j = JSON.parse(apiChart.ToJSON(false, false)); } catch (e) { return null; } '
    'var pa = j && j.graphic && j.graphic.chart && j.graphic.chart.plotArea; '
    'var charts = pa && Array.isArray(pa.charts) ? pa.charts : null; '
    'if (!charts || charts.length !== 1) return null; '
    'var sers = Array.isArray(charts[0].ser) ? charts[0].ser : null; '
    'if (!sers) return null; '
    'var cnt = function (cache) { return cache && typeof cache.ptCount === "number" ? cache.ptCount : (cache && Array.isArray(cache.pt) ? cache.pt.length : null); }; '
    'var out = { series: [], categories: [] }; '
    'for (var i = 0; i < sers.length; i += 1) { '
    'var s = sers[i] || {}; '
    'var val = s.val && s.val.numRef ? s.val.numRef.numCache : null; '
    'var cat = s.cat && s.cat.strRef ? s.cat.strRef.strCache : null; '
    'var tx = s.tx && s.tx.strRef ? s.tx.strRef.strCache : null; '
    'out.series.push({ points: cnt(val), values: eoChartDataPts(val, true), name: eoChartDataPts(tx, false)[0] }); '
    'out.categories.push({ count: cnt(cat), items: eoChartDataPts(cat, false) }); '
    '} '
    'return out; '
    '} '
    'function eoChartDataPts(cache, asNumber) { '
    'var pts = cache && Array.isArray(cache.pt) ? cache.pt : []; var out = []; '
    'for (var i = 0; i < pts.length; i += 1) { var p = pts[i]; if (!p || typeof p.idx !== "number") continue; var v = p.v; out[p.idx] = asNumber ? (typeof v === "number" ? v : Number(v)) : (v === null || v === undefined ? null : String(v)); } '
    'return out; '
    '} '
    'function eoChartIsText(v) { return typeof v === "string" && v.length > 0 && v.length <= 200 && v.indexOf("\\n") < 0 && v.indexOf("\\r") < 0 && v.indexOf("\\t") < 0; } '
    'function eoChartDataWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.chartIndex === "number" && Number.isInteger(args.chartIndex) && args.chartIndex >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (args.series === undefined && args.categories === undefined) return { ok: false, reason: "bad-args" }; '
    'var seriesReq = []; '
    'if (args.series !== undefined) { '
    'if (!Array.isArray(args.series) || args.series.length < 1 || args.series.length > 10) return { ok: false, reason: "bad-args" }; '
    'var seen = {}; '
    'for (var a = 0; a < args.series.length; a += 1) { '
    'var it = args.series[a]; '
    'if (!it || typeof it !== "object" || Array.isArray(it)) return { ok: false, reason: "bad-args" }; '
    'var ks = Object.keys(it); for (var k = 0; k < ks.length; k += 1) { if (ks[k] !== "index" && ks[k] !== "values" && ks[k] !== "name") return { ok: false, reason: "bad-args" }; } '
    'if (!(typeof it.index === "number" && Number.isInteger(it.index) && it.index >= 0 && it.index <= 9) || seen[it.index]) return { ok: false, reason: "bad-args" }; '
    'seen[it.index] = true; '
    'if (it.values === undefined && it.name === undefined) return { ok: false, reason: "bad-args" }; '
    'if (it.values !== undefined) { if (!Array.isArray(it.values) || it.values.length < 1 || it.values.length > 1000) return { ok: false, reason: "bad-args" }; for (var v = 0; v < it.values.length; v += 1) { if (!eoChartIsNum(it.values[v])) return { ok: false, reason: "bad-args" }; } } '
    'if (it.name !== undefined && !eoChartIsText(it.name)) return { ok: false, reason: "bad-args" }; '
    'seriesReq.push(it); '
    '} '
    'seriesReq.sort(function (x, y) { return x.index - y.index; }); '
    '} '
    'if (args.categories !== undefined) { '
    'if (!Array.isArray(args.categories) || args.categories.length < 1 || args.categories.length > 1000) return { ok: false, reason: "bad-args" }; '
    'for (var c = 0; c < args.categories.length; c += 1) { if (!eoChartIsText(args.categories[c])) return { ok: false, reason: "bad-args" }; } '
    '} '
    'var ctx = eoChartCtxOf(args.chartIndex); if (!ctx.ok) return ctx; '
    'if (ctx.ctor !== "CBarChart" && ctx.ctor !== "CLineChart") return { ok: false, reason: "not-a-bar-or-line-chart", typeElCtor: ctx.ctor.slice(0, 40) }; '
    'var apiChart; try { apiChart = ctx.doc.GetAllCharts()[args.chartIndex]; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'var counts = eoChartDataCounts(apiChart); if (!counts) return { ok: false, reason: "internal-missing" }; '
    'for (var s = 0; s < seriesReq.length; s += 1) { '
    'var r = seriesReq[s]; if (r.index >= counts.series.length) return { ok: false, reason: "series-not-found" }; '
    'if (r.values !== undefined && r.values.length !== counts.series[r.index].points) return { ok: false, reason: "length-mismatch" }; '
    '} '
    'if (args.categories !== undefined) { '
    'var cc = counts.categories.length > 0 ? counts.categories[0].count : null; '
    'for (var q = 0; q < counts.categories.length; q += 1) { if (counts.categories[q].count !== cc) return { ok: false, reason: "categories-ambiguous" }; } '
    'if (cc === null || args.categories.length !== cc) return { ok: false, reason: "length-mismatch" }; '
    '} '
    'var needVals = false, needName = false; for (var n = 0; n < seriesReq.length; n += 1) { if (seriesReq[n].values !== undefined) needVals = true; if (seriesReq[n].name !== undefined) needName = true; } '
    'if ((needVals && typeof apiChart.SetSeriaValues !== "function") || (needName && typeof apiChart.SetSeriaName !== "function") || (args.categories !== undefined && typeof apiChart.SetCategoryName !== "function")) return { ok: false, reason: "internal-missing" }; '
    'var raw = ctx.chartRaw; '
    'if (typeof raw.getXLSXFromCache !== "function" || raw.getXLSXFromCache.length !== 0 || typeof raw.setXLSX !== "function" || raw.setXLSX.length !== 1) return { ok: false, reason: "internal-missing" }; '
    'var hp = eoChartHistoryPoint(ctx.doc); if (!hp.ok) return hp; '
    'var applied = []; '
    'try { '
    'for (var w = 0; w < seriesReq.length; w += 1) { var sr = seriesReq[w]; '
    'if (sr.values !== undefined) { apiChart.SetSeriaValues(sr.values, sr.index); applied.push("values:" + sr.index); } '
    'if (sr.name !== undefined) { apiChart.SetSeriaName(sr.name, sr.index); applied.push("name:" + sr.index); } '
    '} '
    'if (args.categories !== undefined) { for (var g = 0; g < args.categories.length; g += 1) { apiChart.SetCategoryName(args.categories[g], g); } applied.push("categories"); } '
    '} catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200), applied: applied }; } '
    'try { var built = raw.getXLSXFromCache(); if (built === null || built === undefined) return { ok: false, reason: "workbook-build-failed", applied: applied }; raw.setXLSX(built); } '
    'catch (e) { return { ok: false, reason: "workbook-build-failed", error: String(e).slice(0, 200), applied: applied }; } '
    'var after = eoChartDataCounts(apiChart); if (!after) return { ok: false, reason: "readback-mismatch" }; '
    'for (var z = 0; z < seriesReq.length; z += 1) { var zr = seriesReq[z]; var as = after.series[zr.index]; if (!as) return { ok: false, reason: "readback-mismatch" }; '
    'if (zr.values !== undefined) { for (var y = 0; y < zr.values.length; y += 1) { if (as.values[y] !== zr.values[y]) return { ok: false, reason: "readback-mismatch" }; } } '
    'if (zr.name !== undefined && as.name !== zr.name) return { ok: false, reason: "readback-mismatch" }; '
    '} '
    'if (args.categories !== undefined) { for (var cz = 0; cz < after.categories.length; cz += 1) { for (var cy = 0; cy < args.categories.length; cy += 1) { if (after.categories[cz].items[cy] !== args.categories[cy]) return { ok: false, reason: "readback-mismatch" }; } } } '
    'return { ok: true, value: { applied: applied, workbook: "rebuilt-from-cache" } }; '
    '} '
)

IMPL = (
    '"docx.chart.data.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (["chartIndex", "series", "categories"].indexOf(keys[i]) < 0) return { ok: false, reason: "unsupported-property" }; } '
    'return eoChartDataWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /17 block.
SUBS = [
    ('after the next live acceptance window)." }, ], };', 'after the next live acceptance window)." }, ' + CHARTDATA_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
]
MARKERS = [
    '"docx.chart.data.write/v1": function', 'function eoChartDataWrite(', 'function eoChartDataCounts(', 'function eoChartDataPts(', 'function eoChartIsText(',
]


def build_block():
    raw = V17_FILE.read_bytes()
    if sha(raw) != V17_FILE_SHA or len(raw) != V17_FILE_SIZE:
        sys.exit(f"REFUSE: /17 block file sha {sha(raw)} / size {len(raw)} != pinned ({V17_FILE_SHA} / {V17_FILE_SIZE}); NO OUTPUT")
    v17 = raw.decode("utf-8").rstrip()
    t = v17
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /18 marker already present in the /17 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/17', 'euro-office-bridge-word-v1/9.3.5.0/18', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v17.encode("utf-8"), t.encode("utf-8")


def main():
    v17, v18 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v18)
    atomic_write_bytes(HERE / "old.txt", v17)
    atomic_write_bytes(HERE / "new.txt", v18)
    print('{"v17_block_sha": "%s", "v17_block_size": %d, "v18_block_sha": "%s", "v18_block_size": %d}' % (sha(v17), len(v17), sha(v18), len(v18)))


if __name__ == "__main__":
    main()
