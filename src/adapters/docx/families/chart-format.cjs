'use strict';

const { norm } = require('../inventory.cjs');
const { pendingRevisionTargetGate, isExemptObjectEdit, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
const { chartRows } = require('./chart-insert.cjs');
const { resolveAnchor, shapeRows } = require('./shape-insert.cjs');
const { imageRows } = require('./image.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { planSelector, resolveDrawingChain, chainFinderSource } = require('./drawing-resolve.cjs');

/**
 * DOCX `chart-format` family (GH #453 U2, NEW_CAPABILITY): format_chart -- the FORMATTING of an EXISTING native chart (series fill / line / marker, group data labels, axis title / number format / orientation / tick label
 * position / gridlines, legend position, title), addressed by the SAME { afterParagraph, ordinal? } chain walk as resize_chart / delete_chart (drawing-resolve.cjs). NEVER the chart's data.
 *
 * THE CONTRACT IS THE GH #453 U1 LIVE EVIDENCE (prod DS, 29 setters one at a time on an existing, reopened chart; the STORED chartN.xml read by the GH #454 reader is the measure): only the setters that LANDED in a
 * place the #454 reader can see are offered, each with the engine call below -- `Hor` setters address the CATEGORY axis, `Ver` setters the VALUE axis of a column chart; the major / minor HORIZONTAL gridlines are the
 * value axis' own, the VERTICAL ones the category axis' own:
 *     title                      SetTitle(text, 13, true)                       -> format.title.text
 *     legend.position            SetLegendPos('bottom' | 'right')               -> format.legend.position (b | r)
 *     series[i].fill             SetSeriesFill(solid, i, false)                 -> format.series[i].fill { solid, RRGGBB }
 *     series[i].line             SetSeriesOutLine(stroke, i, false)             -> format.series[i].line { widthEmu, fill }
 *     series[i].marker           SetMarkerFill / SetMarkerOutLine(.., i, 0, true) -> format.series[i].marker (a LINE chart only)
 *     series[i].marker.symbol / .sizePt  GH #453 U2: NO public setter for either -- routed through the word /11 Bridge (docx.chart.series.marker.write/v1) instead, gated on that Bridge being
 *                                proven on a runtime (chart-series-marker-symbol-size-write-runtime-not-proven, named, FAIL_CLOSED, until then -- the SAME hard gate GH #450 U2 (a)'s exact row
 *                                height uses, since neither field has an existing working path to fall back to). symbol is one of the FIXED, MEASURED names (circle, dash, diamond, dot, none,
 *                                picture, plus, square, star, triangle, x); sizePt an integer 2..72 (ST_MarkerSize). The in-session write is fire-and-forget (the SAME "recorded, never judged"
 *                                discipline every other call in this family's commandBody already uses) -> format.series[i].marker.symbol / .size, read from the stored c:marker/c:symbol,c:size
 *                                (chart-stored-xml.cjs already carried both keys; only the write side was missing).
 *     series[i].dataLabels       SetShowPointDataLabel(i, p, serName, catName, val, percent) for EVERY point p of the series -> format.series[i].dataLabels.points (one c:dLbl per point; the GH #453 U1 S06 raw: a c:dLbl idx=p inside the
 *                                series' c:dLbls). The chart-level SetShowDataLabels is NOT offered: it writes only the chart-type element's c:dLbls, which every series' OWN all-0 c:dLbls overrides -- an invisible effect (S05).
 *     axes.cat.title / axes.val.title   SetHorAxisTitle / SetVerAxisTitle(text, 11, false)
 *     axes.val.numFmt            SetAxieNumFormat(fmt, 'left')                  -> format.axes[val].numFmt   (the category axis' numFmt had NO effect: not offered)
 *     axes.val.orientation       SetVerAxisOrientation(minMax)                  -> format.axes[val].orientation
 *     axes.cat.tickLabelPosition SetHorAxisTickLabelPosition(pos)               -> format.axes[cat].tickLabelPosition
 *     axes.{cat,val}.majorGridlines / axes.val.minorGridlines  SetMajor{Vertical,Horizontal}Gridlines / SetMinorHorizontalGridlines(stroke) -> format.axes[..].majorGridlines / minorGridlines (true only)
 * The VERIFY is the STORED package after the save (docx-write-tools.cjs runChartFormatStoredVerify, the #454 reader): the setter's return value proves nothing. What the live observation CAN see (title, legend position, the
 * series names / values / categories) is judged in-session by verifyPrimitive; the rest is deferred to the stored verify and named so in the evidence.
 *
 * NAMED REFUSALS (nothing is written): the chart DATA (series values / names, categories: the engine writes the chart cache but NOT the embedded workbook -- GH #453 U1 LIVE: workbook matchesCache MISMATCH), the CATEGORY-axis scale and top-level scale keys
 * (min / max / majorUnit / gapWidth / overlap: GH #453 C U2 routes the VALUE-axis scale axes.val.{min,max,majorUnit,minorUnit} and the clustered-column bar { gapWidth, overlap } through the word /16 Bridge; nothing else is offered), a chart type outside the measured set (bar / col / clustered, line), a series part the type does not allow (marker on a bar chart), a series index the chart
 * does not have, a chart-level data-label request (no visible effect), a series rename / removal (they desync the embedded workbook / are unmeasured).
 */

const EMU_PER_MM = 36000;
const HEX_RE = /^[0-9A-Fa-f]{6}$/;
const MAX_TITLE = 200;
const MAX_NUMFMT = 60;
const MAX_SERIES_INDEX = 9;
const LINE_MIN_EMU = 3175;
const LINE_MAX_EMU = 1270000;
const LEGEND_OK = Object.freeze({ bottom: 'b', right: 'r' });
const TICK_POSITIONS = Object.freeze(['none', 'nextTo', 'low', 'high']);
const PLAIN_TEXT_RE = /^[^\r\n\t]*$/;
const GRID_STROKE = Object.freeze({ widthEmu: 9525, color: 'BFBFBF' }); // the neutral hairline a `true` gridline request writes (documented; the stored reader verifies PRESENCE, not colour)
// GH #453 U2: the FIXED, MEASURED symbol table the word /11 Bridge handler's own enum uses (a
// LIVE global-namespace scan, AscFormat.SYMBOL_*) -- a name outside this set is refused,
// unsupported-symbol-name, never guessed or coerced. The handler's own numeric enum values are
// Bridge-internal and never cross this boundary.
const MARKER_SYMBOLS = Object.freeze(['circle', 'dash', 'diamond', 'dot', 'none', 'picture', 'plus', 'square', 'star', 'triangle', 'x']);
const MIN_MARKER_SIZE_PT = 2;
const MAX_MARKER_SIZE_PT = 72; // the ST_MarkerSize schema range, GH #488 U1 v6 LIVE confirmed

const INTENTS = Object.freeze(['format_chart']);
const REFUSAL = Object.freeze({
  DATA: 'chart-data-edit-desyncs-embedded-workbook (the engine updates the chart cache but NOT the embedded workbook -- GH #453 U1 LIVE, workbook matchesCache MISMATCH; nothing is written)',
  SCALE: 'axis-scale-not-supported (the category-axis scale and a top-level min / max / majorUnit / minorUnit / gapWidth / overlap are not offered; the VALUE-axis scale is axes.val.{ min, max, majorUnit, minorUnit } and the clustered-column gap is bar { gapWidth, overlap } -- GH #453 C; nothing is written)',
  GROUP_LABELS: 'chart-data-labels-group-level-has-no-visible-effect (the chart-level c:dLbls is overridden by every series\' own all-0 c:dLbls -- GH #453 U1 S05; ask for series[i].dataLabels; nothing is written)',
  CHART_TYPE: 'chart-type-change-not-supported (only a per-series ChangeChartType exists on the engine -- GH #453 U1 S29 changed more than asked; nothing is written)',
});
// storedChartMarkerHold: INTERNAL, never in the request schema (the validator refuses it from a
// caller) -- set ONLY by docx-write-tools.cjs resolveStoredChartMarkerSteps when the BEFORE
// package already stores every requested markers/series[].marker field .
const TOP_KEYS = ['intent', 'id', 'dependsOn', 'selector', 'title', 'legend', 'series', 'axes', 'markers', 'bar', 'storedChartMarkerHold'];
const DATA_KEYS = ['categories', 'values', 'data', 'seriesName', 'seriesValues', 'categoryNames'];
const SCALE_KEYS = ['gapWidth', 'overlap', 'min', 'max', 'majorUnit', 'minorUnit'];
// GH #453 C U2: the VALUE-axis scale keys axes.val accepts (word /16 Bridge, docx.chart.axisScale.write/v1) and the clustered-column bar keys (docx.chart.barGap.write/v1). Ranges: the SAME bounds the Bridge handler enforces (a request is refused here, before dispatch, never after).
const VAL_SCALE_KEYS = ['min', 'max', 'majorUnit', 'minorUnit'];
const BAR_KEYS = ['gapWidth', 'overlap'];
const MAX_SCALE_ABS = 1e15;
const GAP_WIDTH_MAX = 500;
const OVERLAP_MAX = 100;
const isScaleNum = v => typeof v === 'number' && Number.isFinite(v) && Math.abs(v) <= MAX_SCALE_ABS;

const plainKeys = (o, allowed) => !!o && typeof o === 'object' && !Array.isArray(o) && Object.keys(o).every(k => allowed.includes(k));
const isHex = v => typeof v === 'string' && HEX_RE.test(v);
const isWidth = v => Number.isInteger(v) && v >= LINE_MIN_EMU && v <= LINE_MAX_EMU;
const isText = (v, max) => typeof v === 'string' && !!norm(v) && v.length <= max && PLAIN_TEXT_RE.test(v);
const upper = h => String(h).toUpperCase();

/** a stroke spec { color, widthEmu? } -> null | a named detail */
function strokeProblem(s, where) {
  if (!plainKeys(s, ['color', 'widthEmu']) || !isHex(s.color)) return `${where} must be { color: 6-digit hex, widthEmu? }`;
  if (s.widthEmu !== undefined && !isWidth(s.widthEmu)) return `${where}.widthEmu must be an integer ${LINE_MIN_EMU}..${LINE_MAX_EMU}`;
  return null;
}

/** GH #453 C U2: does the request carry ANY value-axis scale field (hoisted: plan() above the const block uses it). */
function hasAxisScale(op) { return !!(op && op.axes && op.axes.val && VAL_SCALE_KEYS.some(k => op.axes.val[k] !== undefined)); }

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a chart-format intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  const bad = d => ({ ok: false, detail: `step ${index} (format_chart): ${d}` });
  for (const k of Object.keys(step)) {
    if (DATA_KEYS.includes(k)) return bad(REFUSAL.DATA);
    if (SCALE_KEYS.includes(k)) return bad(REFUSAL.SCALE);
    if (k === 'chartType' || k === 'type') return bad(REFUSAL.CHART_TYPE);
    if (k === 'dataLabels') return bad(REFUSAL.GROUP_LABELS);
    if (!TOP_KEYS.includes(k)) return { ok: false, detail: `field-unsupported: step ${index} (format_chart).${k}` };
  }
  // GH #453 "B" (a LIVE finding): PRIMITIVE_INTEGRAL is the
  // DEFAULT here, downgraded to NONE below for a markers.show / series[].marker request -- a
  // Bridge-routed group marker switch and series marker (both of which, per this family's own
  // "RECORDED, never judged" rule above commandBody, have no in-session live proof at all, the
  // SAME field.symbol/.sizePt deferral this header already names) LIVE-measured
  // DISPATCHED_OUTCOME_UNKNOWN on a correctly-persisted write: the Bridge call itself returned
  // `{ok:true}` and the stored package held the requested change, yet the generic
  // classifyDispatchAttempt() still required verifyPreservationCore() (the PRIMITIVE_INTEGRAL
  // gate) to independently PASS before APPLIED -- and that gate never attempted to judge these
  // two fields, so it had nothing to confirm them by. The authority for THIS family's marker
  // fields has always been the post-save stored verify (runChartFormatStoredVerify's own
  // storedMismatches re-judgement, the SAME pattern page-setup.cjs's pageNumbering no-op/
  // SATISFIED fix already relies on) -- PRIMITIVE_INTEGRAL duplicated a check these two fields
  // were never meant to need, and blocked the save before the stored verify ever ran.
  const op = { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  let parts = 0;
  if (step.title !== undefined) { if (!isText(step.title, MAX_TITLE)) return bad(`title must be a non-empty single-line string of at most ${MAX_TITLE} characters`); op.title = step.title; parts += 1; }
  if (step.legend !== undefined) {
    if (!plainKeys(step.legend, ['position']) || !Object.keys(LEGEND_OK).includes(step.legend.position)) return bad(`legend must be { position: ${Object.keys(LEGEND_OK).join(' | ')} } (the measured positions)`);
    op.legend = { position: step.legend.position }; parts += 1;
  }
  if (step.series !== undefined) {
    if (!Array.isArray(step.series) || step.series.length < 1 || step.series.length > MAX_SERIES_INDEX + 1) return bad(`series must be 1..${MAX_SERIES_INDEX + 1} items { index, fill?, line?, marker? }`);
    const seen = new Set(); const out = [];
    for (const s of step.series) {
      if (s && typeof s === 'object' && Object.keys(s).some(k => DATA_KEYS.includes(k) || k === 'name')) return bad(REFUSAL.DATA);
      if (!plainKeys(s, ['index', 'fill', 'line', 'marker', 'dataLabels'])) return bad('each series item must be { index, fill?, line?, marker?, dataLabels? }');
      if (!Number.isInteger(s.index) || s.index < 0 || s.index > MAX_SERIES_INDEX) return bad(`series.index must be an integer 0..${MAX_SERIES_INDEX}`);
      if (seen.has(s.index)) return bad(`series.index ${s.index} is named twice`);
      seen.add(s.index);
      if (s.fill === undefined && s.line === undefined && s.marker === undefined && s.dataLabels === undefined) return bad(`series ${s.index} names no part (fill / line / marker / dataLabels)`);
      const item = { index: s.index };
      if (s.fill !== undefined) { if (!isHex(s.fill)) return bad(`series ${s.index}.fill must be a 6-digit hex colour`); item.fill = upper(s.fill); }
      if (s.line !== undefined) { const p = strokeProblem(s.line, `series ${s.index}.line`); if (p) return bad(p); item.line = { color: upper(s.line.color), ...(s.line.widthEmu !== undefined ? { widthEmu: s.line.widthEmu } : {}) }; }
      if (s.marker !== undefined) {
        if (!plainKeys(s.marker, ['fill', 'line', 'symbol', 'sizePt']) || (s.marker.fill === undefined && s.marker.line === undefined && s.marker.symbol === undefined && s.marker.sizePt === undefined)) return bad(`series ${s.index}.marker must be { fill?, line?, symbol?, sizePt? } with at least one`);
        const mk = {};
        if (s.marker.fill !== undefined) { if (!isHex(s.marker.fill)) return bad(`series ${s.index}.marker.fill must be a 6-digit hex colour`); mk.fill = upper(s.marker.fill); }
        if (s.marker.line !== undefined) { const p = strokeProblem(s.marker.line, `series ${s.index}.marker.line`); if (p) return bad(p); mk.line = { color: upper(s.marker.line.color), ...(s.marker.line.widthEmu !== undefined ? { widthEmu: s.marker.line.widthEmu } : {}) }; }
        // GH #453 U2: symbol / sizePt have NO public setter at all (word /11 Bridge only,
        // docx.chart.series.marker.write/v1) -- the runtime gate is checked later, at classify()/
        // resolve(), not here (the SAME staging the exact-height / grid-sync units already use).
        if (s.marker.symbol !== undefined) { if (!MARKER_SYMBOLS.includes(s.marker.symbol)) return bad(`series ${s.index}.marker.symbol must be one of ${MARKER_SYMBOLS.join(', ')}`); mk.symbol = s.marker.symbol; }
        if (s.marker.sizePt !== undefined) { if (!Number.isInteger(s.marker.sizePt) || s.marker.sizePt < MIN_MARKER_SIZE_PT || s.marker.sizePt > MAX_MARKER_SIZE_PT) return bad(`series ${s.index}.marker.sizePt must be an integer ${MIN_MARKER_SIZE_PT}..${MAX_MARKER_SIZE_PT}`); mk.sizePt = s.marker.sizePt; }
        item.marker = mk;
      }
      if (s.dataLabels !== undefined) {
        const f = s.dataLabels;
        if (!plainKeys(f, ['showVal', 'showCatName', 'showSerName', 'showPercent']) || Object.keys(f).length === 0 || Object.values(f).some(v => typeof v !== 'boolean')) return bad(`series ${s.index}.dataLabels must be { showVal?, showCatName?, showSerName?, showPercent? } booleans, at least one`);
        item.dataLabels = { showVal: f.showVal === true, showCatName: f.showCatName === true, showSerName: f.showSerName === true, showPercent: f.showPercent === true }; // the engine sets all four at once per point: an omitted flag is OFF
      }
      out.push(item);
    }
    op.series = out.sort((a, b) => a.index - b.index); parts += 1;
  }
  if (step.axes !== undefined) {
    if (!plainKeys(step.axes, ['cat', 'val']) || Object.keys(step.axes).length === 0) return bad('axes must be { cat?, val? }');
    const axes = {};
    for (const which of ['cat', 'val']) {
      const a = step.axes[which]; if (a === undefined) continue;
      if (a && typeof a === 'object' && which === 'cat' && SCALE_KEYS.some(k => k in a)) return bad(REFUSAL.SCALE);
      const allowed = which === 'cat' ? ['title', 'tickLabelPosition', 'majorGridlines'] : ['title', 'numFmt', 'orientation', 'majorGridlines', 'minorGridlines', ...VAL_SCALE_KEYS];
      if (!plainKeys(a, allowed) || Object.keys(a).length === 0) return bad(`axes.${which} must be { ${allowed.join(', ')} } (the measured parts of that axis), at least one`);
      const item = {};
      if (a.title !== undefined) { if (!isText(a.title, MAX_TITLE)) return bad(`axes.${which}.title must be a non-empty single-line string of at most ${MAX_TITLE} characters`); item.title = a.title; }
      if (a.numFmt !== undefined) { if (!isText(a.numFmt, MAX_NUMFMT)) return bad(`axes.val.numFmt must be a non-empty single-line number format of at most ${MAX_NUMFMT} characters`); item.numFmt = a.numFmt; }
      if (a.orientation !== undefined) { if (a.orientation !== 'minMax' && a.orientation !== 'maxMin') return bad('axes.val.orientation must be minMax | maxMin'); item.orientation = a.orientation; }
      for (const k of VAL_SCALE_KEYS) if (a[k] !== undefined) { if (!isScaleNum(a[k])) return bad(`axes.val.${k} must be a finite number (|n| <= ${MAX_SCALE_ABS})`); if ((k === 'majorUnit' || k === 'minorUnit') && !(a[k] > 0)) return bad(`axes.val.${k} must be greater than 0`); item[k] = a[k]; }
      if (item.min !== undefined && item.max !== undefined && !(item.min < item.max)) return bad('axes.val.min must be below axes.val.max (min-not-below-max; nothing is written)');
      if (a.tickLabelPosition !== undefined) { if (!TICK_POSITIONS.includes(a.tickLabelPosition)) return bad(`axes.cat.tickLabelPosition must be one of ${TICK_POSITIONS.join(' | ')}`); item.tickLabelPosition = a.tickLabelPosition; }
      for (const g of ['majorGridlines', 'minorGridlines']) if (a[g] !== undefined) { if (a[g] !== true) return bad(`axes.${which}.${g} must be true (removing gridlines has no engine setter; the stored reader verifies presence, not colour)`); item[g] = true; }
      axes[which] = item;
    }
    op.axes = axes; parts += 1;
  }
  // GH #453 "B": the LINE chart's own CHART-TYPE level group marker switch (`c:lineChart/c:marker`)
  // -- a chart-level request, never a series one (every series' marker is hidden/shown TOGETHER
  // by this switch; chart-format.cjs's own prior finding: "the engine has no setter for it
  // either", until the word /13 Bridge). The runtime gate is checked later, at classify()/
  // resolve() (the SAME staging the marker-symbol/size unit already uses), not here; `kind !==
  // 'line'` (scatter/bar) is refused there too, since the stored switch does not exist on them.
  if (step.markers !== undefined) {
    if (!plainKeys(step.markers, ['show']) || typeof step.markers.show !== 'boolean') return bad('markers must be { show: boolean }');
    op.markers = { show: step.markers.show }; parts += 1;
  }
  // GH #453 C U2: the clustered-column group gap / overlap (word /16 Bridge, docx.chart.barGap.write/v1) -- a chart-level request; the runtime gate and the column-chart kind gate are checked later, at classify()/resolve() / requestGate().
  if (step.bar !== undefined) {
    if (!plainKeys(step.bar, BAR_KEYS) || Object.keys(step.bar).length === 0) return bad('bar must be { gapWidth?, overlap? }, at least one');
    const b = {};
    if (step.bar.gapWidth !== undefined) { if (!Number.isInteger(step.bar.gapWidth) || step.bar.gapWidth < 0 || step.bar.gapWidth > GAP_WIDTH_MAX) return bad(`bar.gapWidth must be an integer 0..${GAP_WIDTH_MAX}`); b.gapWidth = step.bar.gapWidth; }
    if (step.bar.overlap !== undefined) { if (!Number.isInteger(step.bar.overlap) || step.bar.overlap < -OVERLAP_MAX || step.bar.overlap > OVERLAP_MAX) return bad(`bar.overlap must be an integer ${-OVERLAP_MAX}..${OVERLAP_MAX}`); b.overlap = step.bar.overlap; }
    op.bar = b; parts += 1;
  }
  if (parts === 0) return bad('at least one of title / legend / series / axes / markers / bar is required');
  // GH #453 "B": the downgrade named above the `op` literal -- a group marker switch and/or a
  // series marker in this step's request (title/legend/axes/fill/line/dataLabels still require
  // the full PRIMITIVE_INTEGRAL side-effect proof; this exemption is scoped to the two
  // no-live-read fields only, never the whole family).
  // GH #453 C U2: the value-axis scale and the bar gap are the SAME kind of no-live-read, Bridge-only field as the two above (judged by the post-save stored verify) -- the SAME PRIMITIVE_INTEGRAL downgrade.
  const isMarkerOp = op.markers !== undefined || (op.series || []).some(s => s.marker !== undefined) || hasAxisScale(op) || op.bar !== undefined;
  if (isMarkerOp) op.preservationMode = 'NONE';
  // storedChartMarkerHold is internal-only and only valid beside the
  // marker fields it holds for -- a caller-supplied hold on a non-marker (or marker+other-field)
  // step is a named refusal, never silently ignored.
  if (step.storedChartMarkerHold !== undefined) {
    if (step.storedChartMarkerHold !== true || !isMarkerOp) return bad('storedChartMarkerHold is internal and only valid beside markers / series[].marker / axes.val scale / bar');
    op.storedChartMarkerHolds = true;
  }
  return { ok: true, operation: op };
}

// ---- the observation ------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];

/** The one live row op.selector's chain resolves to, from a FRESH read -- never cached across calls. */
function targetRow(primary, op) {
  const anchor = resolveAnchor(primary, op.selector.afterParagraph);
  if (!anchor.ok) return { ok: false, reason: `anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` };
  const rows = chartRows(primary);
  if (rows === null) return { ok: false, reason: 'charts-unreadable' };
  const chain = resolveDrawingChain(rows, anchor.target.text, op.selector.ordinal);
  if (!chain.ok) return { ok: false, reason: chain.reason, step: chain.step, count: chain.count };
  return { ok: true, row: chain.row, anchorText: anchor.target.text };
}

// ---- the stored format (the #454 reader's `format` object) ---------------------------------------------------

const axisOf = (format, kind) => (format && Array.isArray(format.axes) ? format.axes.find(a => a && a.kind === kind) || null : null);
const sameColor = (fill, hex) => !!fill && fill.kind === 'solid' && upper(fill.color) === hex;

/** the chart types the U1 evidence covers: a column bar (clustered) and a line chart. GH #453
 * marker-visibility unit: `scatter` is a RECOGNIZED kind too, but ONLY for the marker branch --
 * requestGate() below refuses every other field on it, named, since only the marker write was
 * LIVE-measured on scatter (docx-gh453-marker-visibility-toggle-probe.live.cjs: the existing
 * internal symbol-write path persists `none`/`circle` on scatter identically to line;
 * title/legend/axes/fill/line/dataLabels were never tried on it). */
function chartTypeGate(format) {
  const plot = format && format.plot;
  if (!plot || !plot.type) return { ok: false, reason: 'chart-format-plot-type-unreadable' };
  const barCol = plot.type === 'bar' && plot.barDir === 'col' && plot.grouping === 'clustered' && plot.types.length === 1;
  const line = plot.type === 'line' && plot.types.length === 1;
  const scatter = plot.type === 'scatter' && plot.types.length === 1;
  if (barCol || line) return { ok: true, kind: barCol ? 'bar' : 'line' };
  if (scatter) return { ok: true, kind: 'scatter' };
  return { ok: false, reason: `chart-format-chart-type-unmeasured:${plot.types.join('+')}:${plot.barDir || '-'}:${plot.grouping || '-'}` };
}

/**
 * The requested parts that the STORED format does NOT yet hold -> [{ part, want, have }]; [] = every requested part is stored (SATISFIED, or the stored verify's PASS).
 * `have` is the stored value (never a guess), `want` the request. Pure: the same function judges a classify (before) and the post-save verify (after).
 */
function storedMismatches(op, format) {
  const out = []; const miss = (part, want, have) => out.push({ part, want, have: have === undefined ? null : have });
  if (!format || typeof format !== 'object') return [{ part: '(format)', want: 'readable', have: null }];
  if (op.title !== undefined && !(format.title && format.title.text === op.title)) miss('title', op.title, format.title ? format.title.text : null);
  if (op.legend && !(format.legend && format.legend.position === LEGEND_OK[op.legend.position])) miss('legend.position', LEGEND_OK[op.legend.position], format.legend ? format.legend.position : null);
  // GH #453 "B": the chart-TYPE level group marker switch -- a chart-level request, judged
  // against format.plot.showMarker (chart-stored-xml.cjs's own c:lineChart/c:marker parse),
  // the SAME field the group-hidden refusal below already reads.
  if (op.markers !== undefined && format.plot && format.plot.showMarker !== op.markers.show) miss('markers.show', op.markers.show, format.plot.showMarker);
  for (const s of op.series || []) {
    const row = Array.isArray(format.series) ? format.series[s.index] : null;
    if (!row) { miss(`series[${s.index}]`, 'present', null); continue; }
    if (s.fill !== undefined && !sameColor(row.fill, s.fill)) miss(`series[${s.index}].fill`, s.fill, row.fill ? row.fill.color : null);
    if (s.line !== undefined) {
      const ok = !!row.line && sameColor(row.line.fill, s.line.color) && (s.line.widthEmu === undefined || row.line.widthEmu === s.line.widthEmu);
      if (!ok) miss(`series[${s.index}].line`, s.line, row.line ? { color: row.line.fill ? row.line.fill.color : null, widthEmu: row.line.widthEmu } : null);
    }
    if (s.dataLabels !== undefined) {
      const points = row.dataLabels && Array.isArray(row.dataLabels.points) ? row.dataLabels.points : [];
      const n = Number.isInteger(row.pointCount) ? row.pointCount : 0;
      const flagsEqual = p => !!p && p.deleted !== true && ['showVal', 'showCatName', 'showSerName', 'showPercent'].every(k => p[k] === s.dataLabels[k]);
      const missing = []; for (let i = 0; i < n; i += 1) if (!flagsEqual(points.find(p => p && p.idx === i))) missing.push(i);
      if (n === 0 || missing.length) miss(`series[${s.index}].dataLabels`, { ...s.dataLabels, points: n }, { pointsWithTheRequestedLabel: n - missing.length, of: n });
    }
    if (s.marker !== undefined) {
      // GH #453 v3: the group-level switch `c:lineChart/c:marker val="0"` hides EVERY series marker whatever symbol and colours are stored (LIVE render: a stored `circle` + red fill showed nothing)
      if (format.plot && format.plot.showMarker === false) miss(`series[${s.index}].marker (chart-level marker switch)`, 'on', 'off');
      // GH #453 U2: a stored `none` stays invisible whatever colour is written -- UNLESS the request is itself asking to CHANGE the symbol away from (or deliberately to) 'none', in which case
      // the symbol check two lines below already judges it; this miss is only for a fill/line-only request landing on a chart that is invisible for an UNRELATED reason.
      if (s.marker.symbol === undefined && row.marker && row.marker.symbol === 'none') miss(`series[${s.index}].marker.symbol`, 'a visible marker symbol', 'none');
      if (s.marker.fill !== undefined && !(row.marker && sameColor(row.marker.fill, s.marker.fill))) miss(`series[${s.index}].marker.fill`, s.marker.fill, row.marker && row.marker.fill ? row.marker.fill.color : null);
      if (s.marker.line !== undefined) {
        const ok = !!row.marker && !!row.marker.line && sameColor(row.marker.line.fill, s.marker.line.color) && (s.marker.line.widthEmu === undefined || row.marker.line.widthEmu === s.marker.line.widthEmu);
        if (!ok) miss(`series[${s.index}].marker.line`, s.marker.line, row.marker && row.marker.line ? { color: row.marker.line.fill ? row.marker.line.fill.color : null, widthEmu: row.marker.line.widthEmu } : null);
      }
      // GH #453 U2: symbol / sizePt -- no public setter, word /11 Bridge only (docx.chart.series.marker.write/v1); the stored read (chart-stored-xml.cjs) already carries c:marker's c:symbol/c:size.
      if (s.marker.symbol !== undefined && !(row.marker && row.marker.symbol === s.marker.symbol)) miss(`series[${s.index}].marker.symbol`, s.marker.symbol, row.marker ? row.marker.symbol : null);
      if (s.marker.sizePt !== undefined && !(row.marker && row.marker.size === s.marker.sizePt)) miss(`series[${s.index}].marker.sizePt`, s.marker.sizePt, row.marker ? row.marker.size : null);
    }
  }
  // GH #453 C U2: the bar-group gap / overlap -- judged against format.plot (chart-stored-xml.cjs's own c:gapWidth / c:overlap parse of the chart-type level).
  if (op.bar) for (const k of BAR_KEYS) if (op.bar[k] !== undefined && !(format.plot && typeof format.plot[k] === 'number' && format.plot[k] === op.bar[k])) miss(`bar.${k}`, op.bar[k], format.plot ? format.plot[k] : null);
  for (const which of ['cat', 'val']) {
    const a = op.axes && op.axes[which]; if (!a) continue;
    const ax = axisOf(format, which);
    if (!ax) { miss(`axes.${which}`, 'present', null); continue; }
    if (a.title !== undefined && ax.title !== a.title) miss(`axes.${which}.title`, a.title, ax.title);
    if (a.numFmt !== undefined && ax.numFmt !== a.numFmt) miss(`axes.${which}.numFmt`, a.numFmt, ax.numFmt);
    if (a.orientation !== undefined && ax.orientation !== a.orientation) miss(`axes.${which}.orientation`, a.orientation, ax.orientation);
    for (const k of VAL_SCALE_KEYS) if (a[k] !== undefined && !(typeof ax[k] === 'number' && ax[k] === a[k])) miss(`axes.${which}.${k}`, a[k], ax[k]);
    if (a.tickLabelPosition !== undefined && ax.tickLabelPosition !== a.tickLabelPosition) miss(`axes.${which}.tickLabelPosition`, a.tickLabelPosition, ax.tickLabelPosition);
    if (a.majorGridlines === true && ax.majorGridlines !== true) miss(`axes.${which}.majorGridlines`, true, ax.majorGridlines);
    if (a.minorGridlines === true && ax.minorGridlines !== true) miss(`axes.${which}.minorGridlines`, true, ax.minorGridlines);
  }
  return out;
}

/** the request names a marker -> the chart must be a line or scatter chart; a series index must exist; a data-label request needs the series' stored points */
function requestGate(op, format, kind) {
  // GH #453 marker-visibility unit: a `scatter` kind KIZÁRÓLAG a marker-ágra ismert fel
  // (chartTypeGate() saját komment) -- minden más mezőt nevesítve elutasít, mielőtt a marker
  // ellenőrzés egyáltalán futna, hogy egy scatteren kért title/legend/axes/fill/line/dataLabels
  // sosem csendben menne tovább egy mért SATISFIED/APPLY döntésig.
  if (kind === 'scatter') {
    const nonMarkerField = op.title !== undefined || op.legend !== undefined || op.axes !== undefined || op.markers !== undefined || op.bar !== undefined ||
      (op.series || []).some(s => s.fill !== undefined || s.line !== undefined || s.dataLabels !== undefined);
    if (nonMarkerField) return { ok: false, reason: 'chart-format-scatter-only-marker-measured' };
  }
  if ((op.series || []).some(s => s.marker !== undefined) && kind !== 'line' && kind !== 'scatter') return { ok: false, reason: 'chart-format-marker-needs-a-line-chart' };
  // GH #453 "B": the chart-TYPE level group marker switch exists ONLY on a line chart's own
  // `c:lineChart` element (chart-stored-xml.cjs's own TYPE_TAG) -- a scatter request is already
  // refused above (scatter-only-marker-measured), so `kind` here is 'bar' or 'line'.
  if (op.markers !== undefined && kind !== 'line') return { ok: false, reason: 'chart-format-markers-needs-a-line-chart' };
  // GH #453 C U2: the clustered-column group gap / overlap exists on a COLUMN chart only (kind 'bar' = bar + col + clustered, chartTypeGate); a line chart carries neither. The value-axis scale needs the stored value axis, and a requested min / max must stay
  // ordered against the OTHER stored bound (min-not-below-max, refused before any dispatch).
  if (op.bar !== undefined && kind !== 'bar') return { ok: false, reason: 'chart-format-bar-gap-needs-a-column-chart' };
  if (hasAxisScale(op)) {
    const vax = axisOf(format, 'val');
    if (!vax) return { ok: false, reason: 'chart-format-value-axis-not-stored' };
    const v = op.axes.val;
    const effMin = v.min !== undefined ? v.min : vax.min; const effMax = v.max !== undefined ? v.max : vax.max;
    if (typeof effMin === 'number' && typeof effMax === 'number' && !(effMin < effMax)) return { ok: false, reason: `chart-format-axis-min-not-below-max:min=${effMin}:max=${effMax}` };
  }
  const count = Array.isArray(format.series) ? format.series.length : 0;
  const over = (op.series || []).find(s => s.index >= count);
  if (over) return { ok: false, reason: `chart-format-series-index-out-of-range:index=${over.index}:series=${count}` };
  // GH #453 U2: a request that ITSELF names a symbol is trying to fix exactly this -- storedMismatches() judges that one directly, so it is not refused here.
  const invisible = (op.series || []).find(s => s.marker !== undefined && s.marker.symbol === undefined && format.series[s.index].marker && format.series[s.index].marker.symbol === 'none');
  if (invisible) return { ok: false, reason: `chart-format-marker-symbol-none:index=${invisible.index}` };
  // GH #453 v3: a visible symbol is not enough -- the line chart's own group switch (`c:lineChart/c:marker val="0"`, the "show markers" flag) hides every series marker; the engine has no setter for it either --
  // UNLESS this SAME request also turns the switch ON (GH #453 "B": `markers: { show: true }`, word /13 Bridge), in which case the switch write and the marker write land in the SAME task.
  const groupHidden = (op.series || []).find(s => s.marker !== undefined);
  const explicitShowOn = op.markers !== undefined && op.markers.show === true;
  if (groupHidden && format.plot && format.plot.showMarker === false && !explicitShowOn) return { ok: false, reason: `chart-format-marker-group-hidden:index=${groupHidden.index}` };
  const noPoints = (op.series || []).find(s => s.dataLabels !== undefined && !(Number.isInteger(format.series[s.index].pointCount) && format.series[s.index].pointCount >= 1));
  if (noPoints) return { ok: false, reason: `chart-format-series-has-no-points:index=${noPoints.index}` };
  return { ok: true };
}

// ---- classify / resolve ----------------------------------------------------------------------------

function classifyCore(primary, op, ctx = {}) {
  // the stored format is read ONCE per observation, from the SAVED package: after an earlier APPLIED write in the same task the session holds unsaved changes the package does not -- the stored comparison would be stale
  if (ctx && ctx.priorAppliedThisRun === true) return { state: 'FAIL_CLOSED', evidence: { reason: 'chart-format-stored-state-stale-after-an-earlier-write-in-this-task (format_chart must be the first applied step of its task)' } };
  const t = targetRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `chart-format-${t.reason}`, ...(t.step !== undefined ? { step: t.step } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  const cf = ctx && ctx.enrichment && ctx.enrichment.chartFormats;
  if (!cf || cf.reconciled !== true || !Array.isArray(cf.formats)) return { state: 'FAIL_CLOSED', evidence: { reason: `chart-format-stored-state-unreadable:${(cf && cf.reason) || 'no-stored-format-enrichment'}` } };
  const format = cf.formats[t.row.index];
  if (!format || typeof format !== 'object') return { state: 'FAIL_CLOSED', evidence: { reason: `chart-format-stored-format-unreadable:${typeof format === 'string' ? format : 'missing'}` } };
  const gate = chartTypeGate(format);
  if (!gate.ok) return { state: 'FAIL_CLOSED', evidence: { reason: gate.reason } };
  const req = requestGate(op, format, gate.kind);
  if (!req.ok) return { state: 'FAIL_CLOSED', evidence: { reason: req.reason } };
  const mismatches = storedMismatches(op, format);
  if (mismatches.length === 0) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, chartIndex: t.row.index } };
  return { state: 'APPLY', evidence: { anchor: t.anchorText, chartIndex: t.row.index, parts: mismatches.map(m => m.part) } };
}

// GH #453 U2: ANY series marker symbol/sizePt request routes through the word /11 Bridge --
// unlike GH #450 U2 (b)'s grid-sync, there is NO existing working public-API path for either
// field (same situation as GH #450 U2 (a)'s exact row height), so this is a HARD gate: checked
// FIRST, before any target-matching or state-read (the SAME gate-order fix those two units use).
const hasMarkerSymbolSize = op => (op.series || []).some(s => s.marker && (s.marker.symbol !== undefined || s.marker.sizePt !== undefined));
const MARKER_GATE_REASON = 'chart-series-marker-symbol-size-write-runtime-not-proven';
// GH #453 "B": the chart-level group marker switch (`markers.show`) has NO existing public-API
// path either (chart-format.cjs's own prior finding: "the engine has no setter for it either"),
// so this is the SAME kind of hard gate, checked FIRST -- a `markers` request never silently
// proceeds to the ordinary state-read on a runtime that cannot actually write it.
const hasShowMarker = op => op.markers !== undefined;
// GH #453 C U2: the value-axis scale (axes.val.min/max/majorUnit/minorUnit) and the clustered-column gap/overlap (bar) -- the SAME "no public setter" hard gate as the two above, checked FIRST at classify()/resolve().
const AXISSCALE_GATE_REASON = 'chart-axis-scale-write-runtime-not-proven';
const BARGAP_GATE_REASON = 'chart-bar-gap-write-runtime-not-proven';
const hasBarGap = op => op.bar !== undefined;
const SHOWMARKER_GATE_REASON = 'chart-linechart-showmarker-write-runtime-not-proven';

/** GH #479 U10.v3: a write on an object that is itself a pending change (or lives in a paragraph that is) is refused BEFORE dispatch, named. Only an APPLY decision is subject to it. */
function classify(primary, op, ctx = {}) {
  // GH #453 "B" no-op retry : a markers/series[].marker-ONLY step the
  // BEFORE package already stores (op.storedChartMarkerHolds, set by docx-write-tools.cjs
  // resolveStoredChartMarkerSteps from the saved package, never by a caller) is SATISFIED
  // before any dispatch -- the existing SATISFIED path, no write, no save barrier. The SAME class
  // as GH #466 U1-G8's storedRowFlagsHold and GH #424 WRITE's storedPageNumberingHold: a no-op
  // write never advances the document's version, so the persistence barrier that waits for one
  // cannot succeed (LIVE: task-persistence-barrier-failed / forceSave-unavailable). Checked BEFORE
  // the runtime-write gates below: a true no-op needs no Bridge proof, since nothing is written.
  // the single-field guard (not just the flag): a mixed op (title/legend/axes, or a series item
  // with fill/line/dataLabels) is never granted SATISFIED this way, even if the internal flag
  // were somehow forced -- plan already enforces this at the source, but classify stays
  // robust on its own, the SAME defensive layer page-setup.cjs's own storedPageNumberingHolds
  // check uses.
  if (op.storedChartMarkerHolds === true && op.title === undefined && op.legend === undefined && (op.axes === undefined || (op.axes.cat === undefined && Object.keys(op.axes.val || {}).every(k => VAL_SCALE_KEYS.includes(k))))
    && (op.series || []).every(s => s.marker !== undefined && s.fill === undefined && s.line === undefined && s.dataLabels === undefined)) {
    return { state: 'SATISFIED', evidence: { proof: 'stored-before-package-holds-every-requested-marker-field' } };
  }
  if (hasMarkerSymbolSize(op) && !(primary && primary.internalGate && primary.internalGate.chartSeriesMarkerSymbolSizeWriteBridge === true)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: MARKER_GATE_REASON } };
  }
  if (hasShowMarker(op) && !(primary && primary.internalGate && primary.internalGate.lineChartShowMarkerWriteBridge === true)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: SHOWMARKER_GATE_REASON } };
  }
  if (hasAxisScale(op) && !(primary && primary.internalGate && primary.internalGate.chartAxisScaleWriteBridge === true)) return { state: 'FAIL_CLOSED', evidence: { reason: AXISSCALE_GATE_REASON } };
  if (hasBarGap(op) && !(primary && primary.internalGate && primary.internalGate.chartBarGapWriteBridge === true)) return { state: 'FAIL_CLOSED', evidence: { reason: BARGAP_GATE_REASON } };
  const result = classifyCore(primary, op, ctx);
  if (result.state !== 'APPLY') return result;
  const t = targetRow(primary, op);
  const blocks = blocksOf(primary);
  const anchorIdx = t.ok ? blocks.findIndex(b => b.kind === 'paragraph' && norm(b.text) === norm(t.anchorText)) : -1;
  const hosts = anchorIdx >= 0 && op.selector && Number.isInteger(op.selector.ordinal) ? [anchorIdx + op.selector.ordinal] : [];
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (hasMarkerSymbolSize(op) && !(primary && primary.internalGate && primary.internalGate.chartSeriesMarkerSymbolSizeWriteBridge === true)) {
    return { ok: false, target: null, selector, ambiguity: 'CHART_SERIES_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_NOT_PROVEN' };
  }
  if (hasShowMarker(op) && !(primary && primary.internalGate && primary.internalGate.lineChartShowMarkerWriteBridge === true)) {
    return { ok: false, target: null, selector, ambiguity: 'CHART_LINECHART_SHOWMARKER_WRITE_RUNTIME_NOT_PROVEN' };
  }
  if (hasAxisScale(op) && !(primary && primary.internalGate && primary.internalGate.chartAxisScaleWriteBridge === true)) return { ok: false, target: null, selector, ambiguity: 'CHART_AXIS_SCALE_WRITE_RUNTIME_NOT_PROVEN' };
  if (hasBarGap(op) && !(primary && primary.internalGate && primary.internalGate.chartBarGapWriteBridge === true)) return { ok: false, target: null, selector, ambiguity: 'CHART_BAR_GAP_WRITE_RUNTIME_NOT_PROVEN' };
  const t = targetRow(primary, op);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: String(t.reason).toUpperCase().replace(/-/g, '_') };
  const pointCounts = {};
  for (const s of op.series || []) if (s.dataLabels !== undefined) { const live = Array.isArray(t.row.series) ? t.row.series[s.index] : null; pointCounts[s.index] = live && Array.isArray(live.values) ? live.values.length : 0; }
  return { ok: true, target: { kind: 'chart_format', anchorText: t.anchorText, ordinal: op.selector.ordinal, chartIndex: t.row.index, pointCounts }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'chart_format' && target.anchorText === norm(op.selector.afterParagraph) && target.ordinal === op.selector.ordinal
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'chart-format-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

/** the engine calls of ONE request, in a fixed order, as plain data (the page-side body turns them into setter calls) */
function callsOf(op, pointCounts = {}) {
  const c = [];
  if (op.title !== undefined) c.push({ fn: 'SetTitle', args: [op.title, 13, true] });
  if (op.legend) c.push({ fn: 'SetLegendPos', args: [op.legend.position] });
  // GH #453 "B": the chart-TYPE level group marker switch has no public setter at all -- the
  // word /13 Bridge call instead. Ordered BEFORE the series loop: when a request ALSO turns a
  // series marker on in the SAME task (requestGate's own `explicitShowOn` exception), the group
  // is already visible by the time that call runs (the stored end-state is the same either way --
  // these are independent XML attributes -- but this order reads as the intended sequence).
  if (op.markers !== undefined) c.push({ fn: 'docx.chart.lineChart.showMarker.write/v1', bridge: true, show: op.markers.show });
  // GH #453 C U2: the two word /16 Bridge calls, in this fixed order (the value-axis scale, then the bar gap), BEFORE the series loop like the group marker switch above.
  if (hasAxisScale(op)) c.push({ fn: 'docx.chart.axisScale.write/v1', bridge: true, fields: Object.fromEntries(VAL_SCALE_KEYS.filter(k => op.axes.val[k] !== undefined).map(k => [k, op.axes.val[k]])) });
  if (op.bar !== undefined) c.push({ fn: 'docx.chart.barGap.write/v1', bridge: true, fields: Object.fromEntries(BAR_KEYS.filter(k => op.bar[k] !== undefined).map(k => [k, op.bar[k]])) });
  for (const s of op.series || []) {
    if (s.fill !== undefined) c.push({ fn: 'SetSeriesFill', fill: s.fill, args: [s.index, false] });
    if (s.line !== undefined) c.push({ fn: 'SetSeriesOutLine', stroke: s.line, args: [s.index, false] });
    if (s.marker && s.marker.fill !== undefined) c.push({ fn: 'SetMarkerFill', fill: s.marker.fill, args: [s.index, 0, true] });
    if (s.marker && s.marker.line !== undefined) c.push({ fn: 'SetMarkerOutLine', stroke: s.marker.line, args: [s.index, 0, true] });
    // GH #453 U2: symbol / sizePt have no public setter -- the word /11 Bridge call instead (the SAME single series' marker fill/line above may ALSO be requested in the same step; neither blocks the other).
    if (s.marker && (s.marker.symbol !== undefined || s.marker.sizePt !== undefined)) {
      c.push({ fn: 'docx.chart.series.marker.write/v1', bridge: true, seriesIndex: s.index, ...(s.marker.symbol !== undefined ? { symbolName: s.marker.symbol } : {}), ...(s.marker.sizePt !== undefined ? { sizePt: s.marker.sizePt } : {}) });
    }
    if (s.dataLabels !== undefined) for (let p = 0; p < (pointCounts[s.index] || 0); p += 1) c.push({ fn: 'SetShowPointDataLabel', args: [s.index, p, s.dataLabels.showSerName, s.dataLabels.showCatName, s.dataLabels.showVal, s.dataLabels.showPercent] });
  }
  const cat = op.axes && op.axes.cat; const val = op.axes && op.axes.val;
  if (cat && cat.title !== undefined) c.push({ fn: 'SetHorAxisTitle', args: [cat.title, 11, false] });
  if (val && val.title !== undefined) c.push({ fn: 'SetVerAxisTitle', args: [val.title, 11, false] });
  if (val && val.numFmt !== undefined) c.push({ fn: 'SetAxieNumFormat', args: [val.numFmt, 'left'] });
  if (val && val.orientation !== undefined) c.push({ fn: 'SetVerAxisOrientation', args: [val.orientation === 'minMax'] });
  if (cat && cat.tickLabelPosition !== undefined) c.push({ fn: 'SetHorAxisTickLabelPosition', args: [cat.tickLabelPosition] });
  if (cat && cat.majorGridlines) c.push({ fn: 'SetMajorVerticalGridlines', stroke: GRID_STROKE, args: [] });
  if (val && val.majorGridlines) c.push({ fn: 'SetMajorHorizontalGridlines', stroke: GRID_STROKE, args: [] });
  if (val && val.minorGridlines) c.push({ fn: 'SetMinorHorizontalGridlines', stroke: GRID_STROKE, args: [] });
  return c;
}

function lower(op, target) {
  const calls = callsOf(op, target.pointCounts || {});
  // GH #453 U2: the prelude (bridgeChartSeriesMarkerWrite) is injected only when at least one call
  // is THAT Bridge call -- a request with no symbol/sizePt stays byte-identical to before this unit.
  // GH #453 "B": a SECOND, distinct Bridge call type (`markers.show`) is checked by its OWN fn
  // name -- a request carrying ONLY the showMarker call must not also set bridgeChartSeriesMarkerWrite,
  // and vice versa (each prelude defines its own client function; setting the wrong flag would
  // inject an unused prelude, or leave the needed one missing).
  const needsMarkerBridge = calls.some(c => c.bridge === true && c.fn === 'docx.chart.series.marker.write/v1');
  const needsShowMarkerBridge = calls.some(c => c.bridge === true && c.fn === 'docx.chart.lineChart.showMarker.write/v1');
  const needsAxisScaleBridge = calls.some(c => c.bridge === true && c.fn === 'docx.chart.axisScale.write/v1');
  const needsBarGapBridge = calls.some(c => c.bridge === true && c.fn === 'docx.chart.barGap.write/v1');
  const meta = Object.freeze({ family: 'chart-format', action: 'format_chart', anchorText: target.anchorText, ordinal: target.ordinal, chartIndex: Number.isInteger(target.chartIndex) ? target.chartIndex : null, calls, ...(needsMarkerBridge ? { bridgeChartSeriesMarkerWrite: true } : {}), ...(needsShowMarkerBridge ? { bridgeLineChartShowMarkerWrite: true } : {}), ...(needsAxisScaleBridge ? { bridgeChartAxisScaleWrite: true } : {}), ...(needsBarGapBridge ? { bridgeChartBarGapWrite: true } : {}) });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** One callCommand: re-resolve the chart (the SAME chain walk), then each setter in order; the first failing / missing setter stops with a NAMED reason. */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  ${chainFinderSource('chart')}
  const para = doc.GetElement(__targetParaIndex);
  const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
  const chart = objs.find(d => { try { return d.GetClassType() === 'chart'; } catch (_e) { return false; } });
  if (!chart) return { ok: false, reason: 'chart-gone-live' };
  const rgb = h => Api.CreateRGBColor(parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16));
  const fillOf = h => Api.CreateSolidFill(rgb(h));
  const strokeOf = s => Api.CreateStroke(s.widthEmu === undefined ? 12700 : s.widthEmu, fillOf(s.color));
  const applied = [];
  let axisScaleResult = null; let barGapResult = null; // GH #453 C U2: the RAW Bridge-write results of the two word /16 calls (lifted onto the dispatch result by the driver, the SAME convention as showMarker)
  let showMarkerResult = null; // GH #453 B L1 (a LIVE finding): the command body's own, RAW showMarker Bridge-write result -- never collapsed to a string, so the driver can lift it onto the dispatch result (the SAME named-field convention as the generic path's own rowStage lift).
  const all = typeof doc.GetAllCharts === 'function' ? (doc.GetAllCharts() || []) : [];
  const viaList = Number.isInteger(m.chartIndex) ? all[m.chartIndex] : null;
  for (const c of m.calls) {
    // GH #453 U2/"B": symbol/sizePt and the group marker switch have no public setter -- these
    // TWO call types route through their OWN word Bridge client instead; the SAME "recorded,
    // never judged" discipline every other call here already uses. Dispatched by c.fn, since each
    // capability has its own client function and its own fields shape.
    if (c.bridge === true) {
      // the SAME "missing setter stops the whole command" discipline as the generic 'no-' + c.fn
      // case below -- a missing Bridge client is a STRUCTURAL problem, not a business outcome.
      if (c.fn === 'docx.chart.lineChart.showMarker.write/v1') {
        if (typeof __eoGh453BLineChartShowMarkerWrite !== 'function') return { ok: false, reason: 'no-' + c.fn, applied, listed: all.length };
        const w = __eoGh453BLineChartShowMarkerWrite({ chart: m.chartIndex, show: c.show });
        applied.push({ fn: c.fn, via: 'bridge', ret: w && w.ok === true ? 'ok' : ('bridge:' + (w && w.reason)) });
        showMarkerResult = w;
        continue;
      }
      if (c.fn === 'docx.chart.axisScale.write/v1') {
        if (typeof __eoGh453CChartAxisScaleWrite !== 'function') return { ok: false, reason: 'no-' + c.fn, applied, listed: all.length };
        const w = __eoGh453CChartAxisScaleWrite(Object.assign({ chartIndex: m.chartIndex, axis: 'val' }, c.fields));
        applied.push({ fn: c.fn, via: 'bridge', ret: w && w.ok === true ? 'ok' : ('bridge:' + (w && w.reason)) });
        axisScaleResult = w;
        continue;
      }
      if (c.fn === 'docx.chart.barGap.write/v1') {
        if (typeof __eoGh453CChartBarGapWrite !== 'function') return { ok: false, reason: 'no-' + c.fn, applied, listed: all.length };
        const w = __eoGh453CChartBarGapWrite(Object.assign({ chartIndex: m.chartIndex }, c.fields));
        applied.push({ fn: c.fn, via: 'bridge', ret: w && w.ok === true ? 'ok' : ('bridge:' + (w && w.reason)) });
        barGapResult = w;
        continue;
      }
      if (typeof __eoGh453ChartSeriesMarkerWrite !== 'function') return { ok: false, reason: 'no-' + c.fn, applied, listed: all.length };
      const fields = { chart: m.chartIndex, series: c.seriesIndex };
      if (c.symbolName !== undefined) fields.symbolName = c.symbolName;
      if (c.sizePt !== undefined) fields.sizePt = c.sizePt;
      const w = __eoGh453ChartSeriesMarkerWrite(fields);
      applied.push({ fn: c.fn, via: 'bridge', ret: w && w.ok === true ? 'ok' : ('bridge:' + (w && w.reason)) });
      continue;
    }
    // the paragraph's chart wrapper first; the document's own chart list (the object the GH #453 U1 probe measured every setter on) when the wrapper does not carry the setter
    let target = typeof chart[c.fn] === 'function' ? chart : (viaList && typeof viaList[c.fn] === 'function' ? viaList : null);
    if (!target) return { ok: false, reason: 'no-' + c.fn, applied, listed: all.length };
    let args = c.args;
    if (c.fill !== undefined) args = [fillOf(c.fill)].concat(c.args);
    else if (c.stroke !== undefined) args = [strokeOf(c.stroke)].concat(c.args);
    // a setter's return value proves nothing (GH #453 U1): it is RECORDED, never judged -- the stored package is the measure (the post-save stored verify)
    try { const ret = target[c.fn].apply(target, args); applied.push({ fn: c.fn, via: target === chart ? 'paragraph' : 'list', ret: ret === undefined ? 'undefined' : (ret === null ? 'null' : (typeof ret === 'object' ? 'object' : String(ret))) }); } catch (e) { return { ok: false, reason: c.fn + '-threw', detail: String((e && e.message) || e).slice(0, 160), applied }; }
  }
  return { ok: true, applied, showMarker: showMarkerResult, axisScale: axisScaleResult, barGap: barGapResult };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

const dataKey = r => JSON.stringify([r.series, r.categories]);

/** The parts the LIVE observation can judge (title, legend position) + the data untouched; the rest is DEFERRED to the stored verify and named so. */
function verifyPrimitive(op, before, after) {
  const b = targetRow(before && before.primary, op);
  const a = targetRow(after && after.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const evidence = { anchor: a.anchorText, chartIndex: a.row.index, deferredToStoredVerify: [...new Set(callsOf(op, Object.fromEntries((op.series || []).filter(s => s.dataLabels !== undefined).map(s => [s.index, 1]))).map(c => c.fn).filter(fn => !['SetTitle', 'SetLegendPos'].includes(fn)))] };
  const dataSame = dataKey(a.row) === dataKey(b.row);
  if (!dataSame) return { ok: false, evidence: { ...evidence, reason: 'chart-data-changed-by-a-format-write' } };
  if (op.title !== undefined && !(typeof a.row.title === 'string' && a.row.title === op.title)) return { ok: false, evidence: { ...evidence, reason: 'title-not-as-requested', title: a.row.title } };
  if (op.legend && !(a.row.legend && typeof a.row.legend === 'object' && a.row.legend.present === true && a.row.legend.position === LEGEND_OK[op.legend.position])) return { ok: false, evidence: { ...evidence, reason: 'legend-position-not-as-requested', legend: a.row.legend } };
  return { ok: true, evidence };
}

/** every OTHER chart's full live identity, plus the size / type of the target (a format write changes neither) */
const chartKey = r => JSON.stringify([r.type, r.widthEmu, r.heightEmu, r.paragraph, r.previous, r.series, r.categories, r.title, r.legend]);

function multisetPreserved(beforeRows, afterRows) {
  const pool = afterRows.map(chartKey);
  for (const r of beforeRows) { const i = pool.indexOf(chartKey(r)); if (i < 0) return false; pool.splice(i, 1); }
  return pool.length === 0;
}

function verifyPreservationCore(op, before, after) {
  const b = targetRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const beforeCharts = chartRows(before.primary); const afterCharts = chartRows(after && after.primary);
  if (beforeCharts === null || afterCharts === null) return { ok: false, evidence: { reason: 'the chart list is unobservable (before or after)' } };
  const othersBefore = beforeCharts.filter(r => r !== b.row); const othersAfter = afterCharts.filter(r => r !== a.row);
  const chartsOk = othersAfter.length === othersBefore.length && multisetPreserved(othersBefore, othersAfter);
  const targetShapeOk = b.row.type === a.row.type && b.row.widthEmu === a.row.widthEmu && b.row.heightEmu === a.row.heightEmu && dataKey(b.row) === dataKey(a.row);
  const shapesOk = (shapeRows(before.primary) || []).length === (shapeRows(after && after.primary) || []).length;
  const imagesOk = (imageRows(before.primary) || []).length === (imageRows(after && after.primary) || []).length;
  const sameBody = JSON.stringify(blocksOf(before.primary).map(bl => canonicalBlock(bl))) === JSON.stringify(blocksOf(after && after.primary).map(bl => canonicalBlock(bl)));
  return { ok: chartsOk && targetShapeOk && shapesOk && imagesOk && sameBody, evidence: { chartsOk, targetShapeOk, shapesOk, imagesOk, sameBody } };
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptObjectEdit(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

function wholeTaskChecks(op, finalObservation) {
  const t = targetRow(finalObservation && finalObservation.primary, op);
  return [{ name: `${op.id}: the chart after "${op.selector.afterParagraph}" is still resolvable after the task`, ok: t.ok }];
}

// refs: none -- a chart format write is not a body text unit a later step can name
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  targetRow, storedMismatches, chartTypeGate, requestGate, callsOf, chartKey, INTENTS, REFUSAL, LEGEND_OK, GRID_STROKE, EMU_PER_MM,
  MARKER_SYMBOLS, MIN_MARKER_SIZE_PT, MAX_MARKER_SIZE_PT, hasMarkerSymbolSize, MARKER_GATE_REASON,
  hasShowMarker, SHOWMARKER_GATE_REASON,
  hasAxisScale, hasBarGap, AXISSCALE_GATE_REASON, BARGAP_GATE_REASON, VAL_SCALE_KEYS, BAR_KEYS,
};
