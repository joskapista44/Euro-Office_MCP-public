#!/usr/bin/env python3
"""
Bridge /16, TWO capabilities, built in one deterministic pass over the /15 block (GH #453 "C" U2):
  docx.chart.axisScale.write/v1  { chartIndex, axis: "val", min?, max?, majorUnit?, minorUnit? }
  docx.chart.barGap.write/v1     { chartIndex, gapWidth?, overlap? }

  MEASURED BASIS (GH #453 C technique probe, PROD DS, 10/10 STORED, a maintainer's u453c-probe-live.json; no guess):
    - the chart-TYPE element (chart -> plotArea -> charts[0], the SAME walk word /13 eoChartTypeElOf already uses)
      is a `CBarChart` on a clustered column chart and a `CLineChart` on a line chart;
    - on the CBarChart, `setGapWidth(n)` / `setOverlap(n)` change the own numeric properties `gapWidth` / `overlap` and
      persist to c:gapWidth / c:overlap. (`setGapDepth` was ALSO called by the probe's name match and changed `gapDepth`;
      this handler NEVER calls it -- the product only needs setGapWidth);
    - the VALUE axis is a `CValAx` object hanging off the plot area (found by CONSTRUCTOR NAME among the plot area's own
      properties and array elements; the same object is reachable under more than one key, so identity is deduplicated);
      its `scaling` own property is a `CScaling`; `scaling.setMin(n)` / `scaling.setMax(n)` change `scaling.min` / `.max`,
      `axis.setMajorUnit(n)` / `axis.setMinorUnit(n)` change `axis.majorUnit` / `.minorUnit`; all four persisted to
      c:valAx/c:scaling/c:min|c:max and c:majorUnit|c:minorUnit on a column AND a line chart, canSave true at the sampled
      points, the witness chart untouched.
  TYPE GATE: by the measured constructor name of the chart-type element (the public GetChartType() is NOT reliable for
  these charts: a marker-on line chart reads "unknown", GH #453 B). axisScale: CBarChart | CLineChart; barGap: CBarChart
  ONLY (a line chart carries no gap/overlap). Any other element is refused, naming the observed constructor
  (not-a-bar-or-line-chart / not-a-bar-chart). The product's requestGate (stored plot type / barDir / grouping) is the
  second guard before the Bridge is ever reached.
  A HISTORY POINT is opened on the logic document before the first setter (the #453 B handler's own, harmless
  pattern); refused BEFORE any write when it is unavailable. All argument, chart, type, axis and setter-presence checks
  run BEFORE the history point, so every pre-write refusal is mutation NONE.
  READBACK is the IN-SESSION own property right after each setter (never a persistence proof: the caller's saved-package
  verify is). Named refusals: see the *_REASONS strings below. min >= max (requested together, or against the axis' own
  current numeric min/max) -> min-not-below-max, before any write.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE with these handlers. The LIVE round (a disposable the production host
window) is the acceptance gate before any patchVersion bump ships.

Usage:
  build-rev16.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V15_FILE = HERE.parent / "rev15-candidate" / "bridge-block.js"
V15_FILE_SHA = "d261ef8717d6fdaad7936a178d3f77877d2d8e148e496cbd59160a43629acdf2"
V15_FILE_SIZE = 155383


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


AXISSCALE_REASONS = "bad-args, document-unavailable, chart-not-found, not-a-bar-or-line-chart, internal-missing, value-axis-not-found, value-axis-ambiguous, min-not-below-max, history-point-unavailable, history-point-threw, write-threw, readback-mismatch, unsupported-property"
BARGAP_REASONS = "bad-args, document-unavailable, chart-not-found, not-a-bar-chart, internal-missing, history-point-unavailable, history-point-threw, write-threw, readback-mismatch, unsupported-property"

AXISSCALE_ENTRY = (
    '{ id: "docx.chart.axisScale.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one chart, addressed {chartIndex: 0-based doc.GetAllCharts() index}, axis: \\"val\\" (the VALUE axis only), and at least one of min / max / majorUnit / minorUnit (finite numbers; majorUnit and minorUnit > 0; min < max) -- writes the stored c:valAx/c:scaling/c:min|c:max and c:majorUnit|c:minorUnit through the engine own setters (scaling.setMin / setMax, axis.setMajorUnit / setMinorUnit). '
    'LIVE-MEASURED basis (GH #453 C technique probe, prod DS, STORED on a column AND a line chart): the value axis is the CValAx object hanging off the plot area (found by constructor name, identity-deduplicated), its scaling child a CScaling. '
    'Type gate: the chart-type element constructor name (CBarChart | CLineChart) -- the public GetChartType() is not reliable for these charts; any other element is refused (not-a-bar-or-line-chart), the observed constructor named. A history point is opened before the first setter. '
    'Readback is the IN-SESSION own property after each setter, never a persistence proof (the saved-package verify is). Named refusals: ' + AXISSCALE_REASONS + ' (GH #453 C, word /16)" }, '
)
BARGAP_ENTRY = (
    '{ id: "docx.chart.barGap.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one chart, addressed {chartIndex: 0-based doc.GetAllCharts() index}, and at least one of gapWidth (integer 0..500) / overlap (integer -100..100) -- writes the bar-group c:gapWidth / c:overlap through the chart-type element own setters (setGapWidth / setOverlap; setGapDepth is NEVER called). '
    'LIVE-MEASURED basis (GH #453 C technique probe, prod DS, STORED on a clustered column chart). Type gate: the chart-type element constructor name CBarChart ONLY; a line chart (CLineChart) or any other element is refused (not-a-bar-chart), the observed constructor named. A history point is opened before the first setter. '
    'Readback is the IN-SESSION own property after each setter, never a persistence proof. Named refusals: ' + BARGAP_REASONS + ' (GH #453 C, word /16)" }, '
)

# eoChartRawImplOf (word /11) and eoChartTypeElOf (word /13) are ALREADY in the /15 block -- reused verbatim, never redefined.
HELPER = (
    'function eoChartCtxOf(chartIndex) { '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetAllCharts !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var charts; try { charts = doc.GetAllCharts() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(charts) || !charts[chartIndex]) return { ok: false, reason: "chart-not-found" }; '
    'var chartRaw = eoChartRawImplOf(charts[chartIndex]); '
    'if (!chartRaw) return { ok: false, reason: "internal-missing" }; '
    'var typeEl = eoChartTypeElOf(chartRaw); '
    'if (!typeEl) return { ok: false, reason: "internal-missing" }; '
    'var ctor = ""; try { ctor = typeEl.constructor ? String(typeEl.constructor.name || "") : ""; } catch (e) { ctor = ""; } '
    'return { ok: true, doc: doc, chartRaw: chartRaw, typeEl: typeEl, ctor: ctor }; '
    '} '
    'function eoChartHistoryPoint(doc) { '
    'var logicDoc; try { logicDoc = doc.Document; } catch (e) { logicDoc = null; } '
    'if (!logicDoc || typeof logicDoc.Create_NewHistoryPoint !== "function") return { ok: false, reason: "history-point-unavailable" }; '
    'var desc; try { desc = typeof AscDFH !== "undefined" && AscDFH && AscDFH.historydescription_Document_ApiBuilder !== undefined ? AscDFH.historydescription_Document_ApiBuilder : undefined; } catch (e) { desc = undefined; } '
    'try { logicDoc.Create_NewHistoryPoint(desc); } catch (e) { return { ok: false, reason: "history-point-threw", error: String(e).slice(0, 200) }; } '
    'return { ok: true }; '
    '} '
    'function eoChartValAxOf(chartRaw) { '
    'var pa; try { pa = chartRaw.chart && chartRaw.chart.plotArea; } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'if (!pa) return { ok: false, reason: "internal-missing" }; '
    'var keys; try { keys = Object.keys(pa); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'var found = []; '
    'for (var i = 0; i < keys.length; i += 1) { '
    'var v; try { v = pa[keys[i]]; } catch (e) { continue; } '
    'var list = Array.isArray(v) ? v : [v]; '
    'for (var j = 0; j < list.length; j += 1) { '
    'var o = list[j]; var cn = ""; '
    'try { cn = o && typeof o === "object" && o.constructor ? String(o.constructor.name || "") : ""; } catch (e) { cn = ""; } '
    'if (cn === "CValAx" && found.indexOf(o) < 0) found.push(o); '
    '} '
    '} '
    'if (found.length === 0) return { ok: false, reason: "value-axis-not-found" }; '
    'if (found.length > 1) return { ok: false, reason: "value-axis-ambiguous" }; '
    'return { ok: true, axis: found[0] }; '
    '} '
    'function eoChartIsNum(v) { return typeof v === "number" && isFinite(v) && Math.abs(v) <= 1e15; } '
    'function eoChartAxisScaleWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.chartIndex === "number" && Number.isInteger(args.chartIndex) && args.chartIndex >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (args.axis !== "val") return { ok: false, reason: "bad-args" }; '
    'var fields = ["min", "max", "majorUnit", "minorUnit"]; var req = []; '
    'for (var f = 0; f < fields.length; f += 1) { if (args[fields[f]] !== undefined) { if (!eoChartIsNum(args[fields[f]])) return { ok: false, reason: "bad-args" }; req.push(fields[f]); } } '
    'if (req.length === 0) return { ok: false, reason: "bad-args" }; '
    'if (args.majorUnit !== undefined && !(args.majorUnit > 0)) return { ok: false, reason: "bad-args" }; '
    'if (args.minorUnit !== undefined && !(args.minorUnit > 0)) return { ok: false, reason: "bad-args" }; '
    'if (args.min !== undefined && args.max !== undefined && !(args.min < args.max)) return { ok: false, reason: "min-not-below-max" }; '
    'var ctx = eoChartCtxOf(args.chartIndex); if (!ctx.ok) return ctx; '
    'if (ctx.ctor !== "CBarChart" && ctx.ctor !== "CLineChart") return { ok: false, reason: "not-a-bar-or-line-chart", typeElCtor: ctx.ctor.slice(0, 40) }; '
    'var ax = eoChartValAxOf(ctx.chartRaw); if (!ax.ok) return ax; '
    'var axis = ax.axis; var scaling; try { scaling = axis.scaling; } catch (e) { scaling = null; } '
    'if ((args.min !== undefined || args.max !== undefined) && !(scaling && typeof scaling === "object")) return { ok: false, reason: "internal-missing" }; '
    'if (args.min !== undefined && typeof scaling.setMin !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (args.max !== undefined && typeof scaling.setMax !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (args.majorUnit !== undefined && typeof axis.setMajorUnit !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (args.minorUnit !== undefined && typeof axis.setMinorUnit !== "function") return { ok: false, reason: "internal-missing" }; '
    'var curMin = null, curMax = null; try { if (scaling && typeof scaling.min === "number") curMin = scaling.min; if (scaling && typeof scaling.max === "number") curMax = scaling.max; } catch (e) { curMin = null; curMax = null; } '
    'var effMin = args.min !== undefined ? args.min : curMin; var effMax = args.max !== undefined ? args.max : curMax; '
    'if (typeof effMin === "number" && typeof effMax === "number" && !(effMin < effMax)) return { ok: false, reason: "min-not-below-max" }; '
    'var hp = eoChartHistoryPoint(ctx.doc); if (!hp.ok) return hp; '
    'var applied = []; '
    'try { '
    'if (args.min !== undefined) { scaling.setMin(args.min); applied.push("min"); } '
    'if (args.max !== undefined) { scaling.setMax(args.max); applied.push("max"); } '
    'if (args.majorUnit !== undefined) { axis.setMajorUnit(args.majorUnit); applied.push("majorUnit"); } '
    'if (args.minorUnit !== undefined) { axis.setMinorUnit(args.minorUnit); applied.push("minorUnit"); } '
    '} catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200), applied: applied }; } '
    'var after = {}; '
    'try { if (args.min !== undefined) after.min = scaling.min; if (args.max !== undefined) after.max = scaling.max; if (args.majorUnit !== undefined) after.majorUnit = axis.majorUnit; if (args.minorUnit !== undefined) after.minorUnit = axis.minorUnit; } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'for (var r = 0; r < req.length; r += 1) { if (after[req[r]] !== args[req[r]]) return { ok: false, reason: "readback-mismatch" }; } '
    'var value = { applied: applied }; for (var q = 0; q < req.length; q += 1) value[req[q]] = args[req[q]]; '
    'return { ok: true, value: value }; '
    '} '
    'function eoChartBarGapWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.chartIndex === "number" && Number.isInteger(args.chartIndex) && args.chartIndex >= 0)) return { ok: false, reason: "bad-args" }; '
    'if (args.gapWidth === undefined && args.overlap === undefined) return { ok: false, reason: "bad-args" }; '
    'if (args.gapWidth !== undefined && !(typeof args.gapWidth === "number" && Number.isInteger(args.gapWidth) && args.gapWidth >= 0 && args.gapWidth <= 500)) return { ok: false, reason: "bad-args" }; '
    'if (args.overlap !== undefined && !(typeof args.overlap === "number" && Number.isInteger(args.overlap) && args.overlap >= -100 && args.overlap <= 100)) return { ok: false, reason: "bad-args" }; '
    'var ctx = eoChartCtxOf(args.chartIndex); if (!ctx.ok) return ctx; '
    'if (ctx.ctor !== "CBarChart") return { ok: false, reason: "not-a-bar-chart", typeElCtor: ctx.ctor.slice(0, 40) }; '
    'var el = ctx.typeEl; '
    'if (args.gapWidth !== undefined && typeof el.setGapWidth !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (args.overlap !== undefined && typeof el.setOverlap !== "function") return { ok: false, reason: "internal-missing" }; '
    'var hp = eoChartHistoryPoint(ctx.doc); if (!hp.ok) return hp; '
    'var applied = []; '
    'try { '
    'if (args.gapWidth !== undefined) { el.setGapWidth(args.gapWidth); applied.push("gapWidth"); } '
    'if (args.overlap !== undefined) { el.setOverlap(args.overlap); applied.push("overlap"); } '
    '} catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200), applied: applied }; } '
    'var after; try { after = { gapWidth: el.gapWidth, overlap: el.overlap }; } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'if (args.gapWidth !== undefined && after.gapWidth !== args.gapWidth) return { ok: false, reason: "readback-mismatch" }; '
    'if (args.overlap !== undefined && after.overlap !== args.overlap) return { ok: false, reason: "readback-mismatch" }; '
    'var value = { applied: applied }; if (args.gapWidth !== undefined) value.gapWidth = args.gapWidth; if (args.overlap !== undefined) value.overlap = args.overlap; '
    'return { ok: true, value: value }; '
    '} '
)

IMPL = (
    '"docx.chart.axisScale.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (["chartIndex", "axis", "min", "max", "majorUnit", "minorUnit"].indexOf(keys[i]) < 0) return { ok: false, reason: "unsupported-property" }; } '
    'return eoChartAxisScaleWrite(args); '
    '}, '
    '"docx.chart.barGap.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (["chartIndex", "gapWidth", "overlap"].indexOf(keys[i]) < 0) return { ok: false, reason: "unsupported-property" }; } '
    'return eoChartBarGapWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /15 block.
SUBS = [
    ('(GH #422 U7 READ, word /15)" }, ], };', '(GH #422 U7 READ, word /15)" }, ' + AXISSCALE_ENTRY + BARGAP_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
]
MARKERS = [
    '"docx.chart.axisScale.write/v1": function', '"docx.chart.barGap.write/v1": function',
    'function eoChartAxisScaleWrite(', 'function eoChartBarGapWrite(', 'function eoChartCtxOf(', 'function eoChartValAxOf(', 'function eoChartHistoryPoint(',
]


def build_block():
    raw = V15_FILE.read_bytes()
    if sha(raw) != V15_FILE_SHA or len(raw) != V15_FILE_SIZE:
        sys.exit(f"REFUSE: /15 block file sha {sha(raw)} / size {len(raw)} != pinned ({V15_FILE_SHA} / {V15_FILE_SIZE}); NO OUTPUT")
    v15 = raw.decode("utf-8").rstrip()
    t = v15
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /16 marker already present in the /15 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/15', 'euro-office-bridge-word-v1/9.3.5.0/16', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v15.encode("utf-8"), t.encode("utf-8")


def main():
    v15, v16 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v16)
    atomic_write_bytes(HERE / "old.txt", v15)
    atomic_write_bytes(HERE / "new.txt", v16)
    print('{"v15_block_sha": "%s", "v15_block_size": %d, "v16_block_sha": "%s", "v16_block_size": %d}' % (sha(v15), len(v15), sha(v16), len(v16)))


if __name__ == "__main__":
    main()
