'use strict';

/**
 * Euro-Office DS Bridge v1 -- the MCP-side client (READ pilot; owner GO the owner, owner channel, 2026-10-06, internal tracker;
 * contract docs/DS-BRIDGE-V1-CONTRACT-20261006.md).
 *
 * The bridge lives INSIDE the patched Document Server (`Api.GetEuroOfficeBridge()`), so the client runs in the editor,
 * as part of a callCommand body. `BRIDGE_CLIENT_SRC` is that client: fail-closed gates, in order --
 * BRIDGE_UNAVAILABLE | MANIFEST_MALFORMED | BRIDGE_VERSION_MISMATCH | RUNTIME_VERSION_MISMATCH | PATCH_VERSION_MISMATCH |
 * CAPABILITY_MISSING | CAPABILITY_VERSION_MISMATCH | UNEXPECTED_SHAPE -- plus the bridge's own `{ ok: false, reason }`.
 * It never falls back to a direct internal call, never names an internal method, and only ever asks for a capability
 * ID the manifest advertises.
 *
 *   __eoBridgeRead(capabilityId, capabilityVersion, expectedRuntime, args, valueType)
 *     -> { ok: true, value } | { ok: false, reason }
 * expectedRuntime is runtime-identity.cjs RUNTIMES.<format> ({ documentServerVersion, patchVersion }) -- the served
 * manifest's stable identity (owner decision (B), internal tracker). The manifest's `documentServerBuild` (the DS
 * cache key at patch-build time) and the editor URL's cache key are NOT compared: a DS restart regenerates the key on
 * unchanged content.
 */
const { BRIDGE_MAJOR } = require('../../core/runtime-identity.cjs');

const BRIDGE_CAPABILITIES = Object.freeze({
  BOLD_READ: Object.freeze({ id: 'textStyle.bold.read/v1', version: 1, valueType: 'boolean' }),
  ITALIC_READ: Object.freeze({ id: 'textStyle.italic.read/v1', version: 1, valueType: 'boolean' }),
  APPEARANCE_READ: Object.freeze({ id: 'range.appearance.read/v1', version: 1, valueType: 'object' }),
  FILTER_FIELDS_READ: Object.freeze({ id: 'sheet.autoFilter.fieldIdentity.read/v1', version: 1, valueType: 'object' }),
  COL_BREAKS_READ: Object.freeze({ id: 'sheet.columnBreaks.read/v1', version: 1, valueType: 'object' }),
  FREEZE_READ: Object.freeze({ id: 'sheet.freezeState.read/v1', version: 1, valueType: 'object' }),
  DRAWING_ANCHOR_READ: Object.freeze({ id: 'drawing.anchor.read/v1', version: 1, valueType: 'object' }),
  DRAWING_TEXT_READ: Object.freeze({ id: 'drawing.text.read/v1', version: 1, valueType: 'string' }),
  COL_WIDTH_CANON_READ: Object.freeze({ id: 'sheet.columnWidth.canonicalize/v1', version: 1, valueType: 'object' }),
  CHART_LABELS_EFFECTIVE_READ: Object.freeze({ id: 'chart.dataLabels.effective.read/v1', version: 1, valueType: 'object' }),
  // Word bridge (W-B1920-C1 cutover, card an internal branch; contract
  // documentserver-patches/9.3.4.60/euro-office-bridge-word-v1/bridge-block.js, SZO SZERINT atvett ID/kontraktus):
  DOCX_LIST_LEVEL_FORMAT_READ: Object.freeze({ id: 'docx.numbering.levelFormat.read/v1', version: 1, valueType: 'object' }),
  DOCX_TABLE_GRID_READ: Object.freeze({ id: 'docx.table.effectiveGrid.read/v1', version: 1, valueType: 'object' }),
  // M11.5e.4 (M11.5 continuous mandate, internal tracker): B21 (section variant state read, word /3 only).
  DOCX_SECTION_VARIANT_STATE_READ: Object.freeze({ id: 'docx.section.variantState.read/v1', version: 1, valueType: 'object' }),
  // GH #293 L7 (word /5 only): one list item -> the WHOLE affected set of its numbering document-wide (table cells included), the
  // other lists on the same definition with their overrides and order; the set_numbering / set_list_type co-member guards read it.
  DOCX_LIST_MEMBERS_READ: Object.freeze({ id: 'docx.numbering.listMembers.read/v1', version: 1, valueType: 'object' }),
  // B11 /3 COMBINED (internal tracker): both READ capabilities of the /2->/3 operation; the xlsx driver's
  // dependency inventory (dependentsBridgeBody) reads through them after the B11 cutover.
  DEFINED_NAMES_READ: Object.freeze({ id: 'workbook.definedNames.read/v1', version: 1, valueType: 'object' }),
  VALIDATIONS_READ: Object.freeze({ id: 'range.validations.read/v1', version: 1, valueType: 'object' }),
  // Wave B READ /4 (owner order owner channel 2026-10-08 point 9; design docs/DS-BRIDGE-WAVE-B-READ-DESIGN-20261008.md):
  // the B05 READ, B09 and B13 cutovers read through these; a /3 runtime refuses them (PATCH_VERSION_MISMATCH).
  ALIGN_EXT_READ: Object.freeze({ id: 'range.alignmentExt.read/v1', version: 1, valueType: 'object' }),
  PRINT_SETTINGS_READ: Object.freeze({ id: 'sheet.printSettings.read/v1', version: 1, valueType: 'object' }),
  // GH #354/#355 (/21 only): v1 + headerMargin / footerMargin (mm as stored, null = unset) + pageOrder (downThenOver | overThenDown | null)
  PRINT_SETTINGS_READ_V2: Object.freeze({ id: 'sheet.printSettings.read/v2', version: 2, valueType: 'object' }),
  // GH #344 (/21 only): per COLOUR-filter column of the sheet AutoFilter { field (1-based), kind, colour {form..} | null, slot }
  COLOR_FILTER_READ: Object.freeze({ id: 'sheet.autoFilter.colorFilter.read/v1', version: 1, valueType: 'object' }),
  // GH #346 (/21 only): ONE style target of one chart (chart | plotArea | title | legend | series | dataPoint): { element, fill, outline, outlineWidthEmu }
  CHART_STYLE_READ: Object.freeze({ id: 'chart.series.style.read/v1', version: 1, valueType: 'object' }),
  PIVOT_STATE_READ: Object.freeze({ id: 'pivot.state.read/v1', version: 1, valueType: 'object' }),
  // X-O03/6b (internal tracker; X-O03/4 LIVE r4 FOUND_READ_PATH, X-O03/5 design doc, X-O03/6a LIVE
  // r6): a scatter chart series' Y-value array -- the PUBLIC chartApi's GetValues() is a formula
  // string or THROWS on scatter (X-O03/1, internal tracker), this reads the internal model
  // instead, through the SAME entry point as chart.dataLabels.effective.read/v1 (X-O03/6a
  // confirmed `===`). Served only on patchVersion /9.
  SCATTER_Y_READ: Object.freeze({ id: 'chart.series.scatterY.read/v1', version: 1, valueType: 'object' }),
  // X-O04/10 (internal tracker; design docs/X-O04-9-CHART-STYLE-READ-BRIDGE-DESIGN-20261014.md,
  // reviewed and accepted): both chains are X-O04/4..X-O04/8 LIVE VERIFIED. { fill, outline } per series -- each a 6-hex-digit
  // RGB string or null (a PROVEN valid model state, not a guess). Served only on patchVersion /11.
  MARKER_STYLE_READ: Object.freeze({ id: 'chart.series.markerStyle.read/v1', version: 1, valueType: 'object' }),
  // { verticalGridlines, horizontalGridlines } per chart -- each a 6-hex-digit RGB string or null.
  // The cross-binding X-O04/8 found (SetMajorVerticalGridlines's colour lands on
  // getHorizontalAxis(), and vice versa) is hidden entirely inside the DS-side handler; this client
  // only ever sees the PUBLIC setter's own semantics. Served only on patchVersion /11.
  GRIDLINES_COLOR_READ: Object.freeze({ id: 'chart.axis.majorGridlinesColor.read/v1', version: 1, valueType: 'object' }),
  // X-O05/2 (internal tracker; X-O05/1 LIVE WORKS_PERSISTED_READABLE, reviewed and accepted): a
  // chart series' own c:order index -- the PUBLIC chartApi has no order getter; the internal
  // model's OWN getOrder() method does (series.private_GetSeries() on the public wrapper; the
  // Bridge's internal chart-type resolution already lands one level further in, so the handler
  // calls it directly on the resolved internal series object, same convention as
  // MARKER_STYLE_READ's `s.marker` one line above -- no `.private_GetSeries()` needed there
  // either). { order } -- a non-negative integer, never guessed; getOrder() itself, not a data
  // field, so no risk of reading an unsynchronized cache. Served only on patchVersion /12.
  SERIES_ORDER_READ: Object.freeze({ id: 'chart.series.order.read/v1', version: 1, valueType: 'object' }),
  // X-O05/2 (the OTHER X-O05/1 axis; LIVE re-measured and reviewed and accepted): a BAR chart's
  // own gapWidth/overlap -- there is no PUBLIC getter and no internal METHOD either, unlike every
  // other migrated axis in this file; the LIVE re-measurement read the internal DATA field
  // DIRECTLY and confirmed it survives both the same session (right after the setter) and a fresh
  // reopen with no further write -- not an unsynchronized write-time-only mirror. { gapWidth,
  // overlap }, both numbers, read ONLY on a bar-type chart (the LIVE measurement was bar-only;
  // every other chart type is unmeasured for this field and refuses by name, never a guessed
  // number or null). Served only on patchVersion /12.
  GAP_OVERLAP_READ: Object.freeze({ id: 'chart.bar.gapOverlap.read/v1', version: 1, valueType: 'object' }),
  // X-O08 (zero LIVE, 2026-10-15): a shape's fill/line colour -- the PUBLIC GetFill()/GetLine().GetFill()
  // wrappers only ever expose the TYPE ("solid"/"nofill", X-O08-7 WRITE_ONLY finding, confirmed
  // again by two independent LIVE rounds), never the RGB value. The handler reads the TYPE through
  // the public getter first (never guessed) and, ONLY when it is "solid", the actual byte value
  // through the internal model (the public wrapper's own `.Drawing` field -- the SAME access
  // `drawing.anchor.read/v1`/`drawing.text.read/v1` already use -- then `.spPr[.ln].Fill.fill.
  // color.color.RGBA`, X-O08 LIVE VERIFIED session+reopen, both the fill chain and the line chain,
  // on three shapes with three distinct colours + a no-stroke edge + a noFill edge). { fill, line}
  // -- each either a 6-hex-digit RGB string, the named reason `noFill`/`noLine`, a named
  // `notMeasured:<type>` for any non-solid fill type (gradient/pattern/picture -- never guessed,
  // X-O08 never measured those), or an UNOBSERVABLE chain-break reason if the type says solid but
  // the internal chain still breaks (a genuine anomaly, not swallowed).
  // Served on patchVersion /14 (the real rev14-candidate/bridge-block.js built on top of
  // /13's actual bytes, XLSX_V14 added to runtime-identity.cjs ACCEPTED_RUNTIMES.xlsx and to the
  // B03/B05 Bridge-write runtime lists -- the B03/B05 handlers are untouched, /14 adds only this
  // ONE READ capability). On any runtime older than /14 this client-side wiring degrades
  // gracefully to UNOBSERVABLE, by design (same shared `bridgeAxis` convention every other migrated
  // axis in this file uses).
  FILL_LINE_COLOR_READ: Object.freeze({ id: 'drawing.fillLineColor.read/v1', version: 1, valueType: 'object' }),
  // GH #139 B /16 (design docs/GH139-B16-CHART-STYLE-READ-DESIGN.md;
  // LIVE MEASURED: write+session+reopen round trip, S1==S2 on every
  // chart): the measured READ counterpart of the WRITE-ONLY `markerSymbol`/`lineStyle` style
  // targets (/15, MARKER_SYMBOL_WRITE_ID/LINE_STYLE_WRITE_ID, charts.cjs) -- the SAME
  // `series.marker` object `MARKER_STYLE_READ` already reads fill/outline off (symbol/size are
  // different fields on it), and the series' own `spPr.ln.prstDash` / `smooth` fields. { symbol,
  // size } / { dash, smooth }, each either the model's own measured value, null (never written --
  // the model's own unset state, never a guessed default), or a NAMED UNOBSERVABLE string for an
  // unmapped token/code or a field the series' own type never carries (e.g. `smooth` on a bar
  // series). Served only on patchVersion /16.
  MARKER_SYMBOL_READ: Object.freeze({ id: 'chart.series.markerSymbol.read/v1', version: 1, valueType: 'object' }),
  LINE_STYLE_READ: Object.freeze({ id: 'chart.series.lineStyle.read/v1', version: 1, valueType: 'object' }),
  // GH #326 / #327 (owner decision, path A): a sheet's protection state, the
  // 15 named Excel flags, and (with a range) the non-empty unlocked / hidden-formula cells -- the engine's own
  // sheetProtection object carries credential fields (algorithmName/hashValue/saltValue/spinCount/password/
  // temporaryPassword), NEVER read or enumerated by the handler; only the 15 named booleans + `protected` pass
  // through (docs/DS-9.3.5-BRIDGE17-PROTECTION-READ.md). { protected, forbids, cells? } -- `cells` only when a
  // range is asked, out of this unit's scope (client-wiring only; the #326 guard / #327 redaction units consume
  // it later). Served only on patchVersion /17; a /16 runtime correctly refuses with CAPABILITY_MISSING (same
  // shared `bridgeAxis` convention every other migrated axis in this file uses) -- compatibility-first, the
  // ACCEPTED list carries both /16 and /17 so a DS /16 -> /17 apply causes no product outage.
  PROTECTION_READ: Object.freeze({ id: 'sheet.protection.read/v1', version: 1, valueType: 'object' }),
  // GH #298 D (owner decision, path A, order A: read_tables before read_hyperlinks): every Excel Table of a
  // sheet -- name, A1 range, header/totals rows, column names, style flags, autoFilter PRESENCE only (its own
  // range/filter detail is out of scope). { tables: [{ name, ref, headerRow, totalsRow, columns, style,
  // autoFilter }] }, document order (docs/DS-9.3.5-BRIDGE18-HYPERLINKS-TABLES-READ.md). Served only on
  // patchVersion /18; a /16 or /17 runtime correctly refuses with CAPABILITY_MISSING (same shared `bridgeAxis`
  // convention every other migrated axis in this file uses) -- compatibility-first, the ACCEPTED list carries
  // /16 + /17 + /18 so a DS /17 -> /18 apply causes no product outage.
  TABLES_READ: Object.freeze({ id: 'sheet.tables.read/v1', version: 1, valueType: 'object' }),
  // GH #361 route probe, route (c) (NOT installed anywhere -- documentserver-patches/9.3.5.0/euro-office-
  // bridge-v1/rev28-table-autofilter-criteria-candidate/, candidate only): one Excel Table's own AutoFilter
  // { present, range, fields } -- a candidate-only capability: range (the table's own AutoFilter range)
  // and per-column criteria (fields: colId plus a value filter's selected keys or a custom filter's
  // and/conditions, LIVE-measured against a real fixture, NOT a guess -- unmeasured sub-fields carry a
  // named unverified gap instead of a guessed value). On any runtime without /28 this degrades to the SAME
  // 'UNOBSERVABLE:CAPABILITY_MISSING' every other not-yet-installed capability already degrades to.
  TABLE_AUTOFILTER_CRITERIA_READ: Object.freeze({ id: 'sheet.table.autoFilter.criteria.read/v1', version: 1, valueType: 'object' }),
  // GH #363 2nd unit (NOT installed anywhere -- documentserver-patches/9.3.5.0/euro-office-bridge-v1/
  // rev28-table-autofilter-criteria-candidate/, EXTENDED with this second capability, candidate only):
  // up to 200 named cells (sheet + A1 list) -> each cell's conditional-format-EVALUATED fill, read
  // through the worksheet's own getCompiledStyle(row, col) getter (0-based, derived from the A1
  // address) -- ONLY the fill is read (style.getFill() -> getColor()/getSolidFill()); every other
  // compiled-style field (font, border, number format, ...) is NOT attempted. LIVE-measured (docs/
  // GH363-CF-EFFECTIVE-READBACK-MEASUREMENT-20261105.md, docs/evidence/gh363-cf-effective-readback-
  // live-20261105/internal-route-probe-v2-measured.json): a firing cell's compiled style carries the
  // rule's own fill (16711680 == #FF0000); a non-firing cell's compiled style is null. On any runtime
  // without /28 this degrades to the SAME 'UNOBSERVABLE:CAPABILITY_MISSING' every other not-yet-
  // installed capability already degrades to.
  COMPILED_STYLE_READ: Object.freeze({ id: 'sheet.cells.compiledStyle.read/v1', version: 1, valueType: 'object' }),
  // GH #356/#357 (/23 only): one sheet's rendered print page count { pages } -- the editor's own calcPagesPrint, the live model untouched
  PRINT_PAGE_COUNT_READ: Object.freeze({ id: 'sheet.printPageCount.read/v1', version: 1, valueType: 'object' }),
  // GH #338-#342 (/24 only, docs/DS-9.3.5-BRIDGE24-WORKBOOK-PROTECTION-DESIGN.md W1): the workbook-level structure
  // lock { lockStructure } -- the counterpart of PROTECTION_READ's per-SHEET axis above, one value for the whole
  // workbook. Served only on /24; a pre-/24 runtime refuses with CAPABILITY_MISSING (same shared `bridgeAxis`
  // convention every other migrated axis in this file uses) -- the W1 gate itself (adapter.cjs workbookGate)
  // treats that refusal as a deliberate pass-through, not a fail-closed one (see the design doc).
  WORKBOOK_PROTECTION_READ: Object.freeze({ id: 'workbook.protection.read/v1', version: 1, valueType: 'object' }),
  // GH #300 L1 (owner decision, path A, order A: after read_tables): every hyperlink of a sheet -- the A1 ref
  // ($-stripped), target address, internal location, screen-tip, kind (external/internal/unknown:<n> from the
  // engine's own hyperlink-type code). The DISPLAYED text is NOT part of this output -- it is the cell's own
  // value (read_range covers that). { links: [{ ref, address, location, tooltip, kind }] }, row-then-column
  // order (docs/DS-9.3.5-BRIDGE18-HYPERLINKS-TABLES-READ.md). Served only on patchVersion /18; a /16 or /17
  // runtime correctly refuses with CAPABILITY_MISSING (same shared `bridgeAxis` convention).
  HYPERLINKS_READ: Object.freeze({ id: 'sheet.hyperlinks.read/v1', version: 1, valueType: 'object' }),
  // GH #365 option C U2 (owner GO; follows U1): one sheet name -> { veryHidden }, true only when the engine model carries BOTH
  // bHidden===true AND the new bEoVeryHidden===true field U1's own 3-step engine REPLACE
  // introduces (docs/GH365-VERYHIDDEN-SHEET-STATE-SOURCE-CONTRACT-20261105.md "3. EGYSEG"). On any
  // runtime without /29 this degrades to the SAME 'UNOBSERVABLE:CAPABILITY_MISSING' every other
  // not-yet-installed capability already degrades to -- read_sheet_state's own 'hidden' +
  // visibilityDetail shape stays byte-identical pre-/29 (sheet-state-read.cjs).
  VERY_HIDDEN_READ: Object.freeze({ id: 'sheet.veryHidden.read/v1', version: 1, valueType: 'object' }),
  // GH #428 (word /7 only): the document's own write-protection state -- { present, edit, enforcement,
  // rawEdit }, read from the internal DocumentProtection object's own `edit`/`enforcement` FIELDS
  // directly (the review decision on this card: the object's getters are never called, only its
  // own fields are read). present is true ONLY when enforcement===true; the measured unprotected
  // shape (enforcement===null) answers present:false, not a refusal. Hash/salt/algorithm/password-
  // related fields on the same object are never read by the Bridge handler at all. Served only on
  // patchVersion /7; a pre-/7 runtime correctly refuses with CAPABILITY_MISSING (same shared
  // `bridgeAxis` convention every other migrated axis in this file uses).
  DOCUMENT_PROTECTION_READ: Object.freeze({ id: 'docx.document.protection.read/v1', version: 1, valueType: 'object' }),
  // GH #481 U2b (parent #370, review finding on U2): footnote/endnote numbering has no public
  // READ either (GH #412) -- the WRITE capability's own verifyPrimitive/verifyPreservation can
  // never prove its terminal state against the generic live snapshot without this companion READ
  // (and without a proven LIVE_VERIFY, the session's own persistence barrier never fires --
  // src/core/persistence/verified-writes.cjs -- so the write would never become durable). Section
  // scope reads the section's own raw SetFootnote*/SetEndnote*-paired Get* methods; document scope
  // reads Get{Footnote,Endnote}Pr()'s plain-data sample -- the SAME raw objects the write
  // capability's own handler reaches, same enum-name resolution (reverse of the write side's
  // PascalCase lookup).
  DOCX_GH481_NOTES_NUMBERING_READ: Object.freeze({ id: 'docx.notes.numbering.read/v1', version: 1, valueType: 'object' }),
  // GH #422 U7: ONE paragraph's COMPLEX-field spans in PUBLIC run indexes ({ paragraph: 0-based doc element index } -> { paragraph, runCount, fields: [{ index, kind, beginRun, separateRun, endRun, codeRuns, resultRuns, nestedIn } | { index, kind, unresolved }] }).
  // The public run API cannot tell a field's own runs (begin marker, instruction, separate marker, cached result, end marker) from plain runs (GH #422 U6, LIVE on prod DS /11); the raw paragraph can (GetAllFields + the container's marker objects by reference identity). Word /15.
  DOCX_GH422_FIELDSPANS_READ: Object.freeze({ id: 'docx.paragraph.fieldSpans.read/v1', version: 1, valueType: 'object' }),
});

/**
 * B15 /5 (owner GO the owner, owner channel 2026-10-09 msg 33257, internal tracker): NOT a READ. A RUNTIME_HYDRATION capability
 * makes a non-active sheet's ephemeral editor view available and returns no document data; it is served ONLY through the
 * bridge's own hydrate() entry (read() refuses it), so the READ contract above is untouched. Allowed: an ephemeral,
 * session-only view object. Forbidden: document content/structure, history/undo, persistent metadata, dirty/save state.
 */
const BRIDGE_HYDRATIONS = Object.freeze({
  SHEET_MODEL_READY: Object.freeze({ id: 'sheet.model.ensureReady/v1', version: 1 }),
});

const BRIDGE_CLIENT_SRC = `
  const __eoBridgeRead = (capabilityId, capabilityVersion, expectedRuntime, args, valueType) => {
    let bridge;
    try { bridge = typeof Api.GetEuroOfficeBridge === 'function' ? Api.GetEuroOfficeBridge() : null; } catch (err) { bridge = null; }
    if (!bridge || typeof bridge.manifest !== 'function' || typeof bridge.read !== 'function') return { ok: false, reason: 'BRIDGE_UNAVAILABLE' };
    let m;
    try { m = bridge.manifest(); } catch (err) { return { ok: false, reason: 'BRIDGE_UNAVAILABLE' }; }
    if (!m || typeof m !== 'object' || typeof m.bridgeVersion !== 'string' || typeof m.documentServerVersion !== 'string' || typeof m.patchVersion !== 'string' || !Array.isArray(m.capabilities)) return { ok: false, reason: 'MANIFEST_MALFORMED' };
    if (Number(m.bridgeVersion.split('.')[0]) !== ${BRIDGE_MAJOR}) return { ok: false, reason: 'BRIDGE_VERSION_MISMATCH' };
    const accepted = (Array.isArray(expectedRuntime) ? expectedRuntime : [expectedRuntime]).filter(e => e && typeof e === 'object');
    if (!accepted.some(e => m.documentServerVersion === e.documentServerVersion)) return { ok: false, reason: 'RUNTIME_VERSION_MISMATCH' };
    if (!accepted.some(e => m.documentServerVersion === e.documentServerVersion && m.patchVersion === e.patchVersion)) return { ok: false, reason: 'PATCH_VERSION_MISMATCH' };
    const named = m.capabilities.filter(c => c && c.id === capabilityId);
    if (named.length === 0) return { ok: false, reason: 'CAPABILITY_MISSING' };
    const versioned = named.filter(c => c.version === capabilityVersion);
    if (versioned.length === 0) return { ok: false, reason: 'CAPABILITY_VERSION_MISMATCH' };
    const cap = versioned.filter(c => c.kind === 'READ' && c.mutation === 'NO');
    if (cap.length !== 1) return { ok: false, reason: 'CAPABILITY_MISSING' };
    let r;
    try { r = bridge.read(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return { ok: false, reason: 'UNEXPECTED_SHAPE' };
    const keys = Object.keys(r).sort().join(',');
    if (r.ok === true) return keys === 'ok,value' && typeof r.value === valueType ? { ok: true, value: r.value } : { ok: false, reason: 'UNEXPECTED_SHAPE' };
    return keys === 'ok,reason' && typeof r.reason === 'string' && r.reason ? { ok: false, reason: 'BRIDGE:' + r.reason } : { ok: false, reason: 'UNEXPECTED_SHAPE' };
  };
`;

/**
 * The hydration client, included ONLY in a body that hydrates (never in the READ client above, so a read-only query
 * stays byte-identical). Same fail-closed gates in the same order as __eoBridgeRead, then: the advertised entry must be
 * kind RUNTIME_HYDRATION + mutation EPHEMERAL_VIEW_ONLY, the bridge must expose hydrate(), and success is exactly
 * { ok: true, value: { modelReady: true } }. No fallback to a direct internal call exists here or in the driver.
 *   __eoBridgeHydrate(capabilityId, capabilityVersion, expectedRuntime, args) -> { ok: true } | { ok: false, reason }
 */
const BRIDGE_HYDRATE_CLIENT_SRC = `
  const __eoBridgeHydrate = (capabilityId, capabilityVersion, expectedRuntime, args) => {
    let bridge;
    try { bridge = typeof Api.GetEuroOfficeBridge === 'function' ? Api.GetEuroOfficeBridge() : null; } catch (err) { bridge = null; }
    if (!bridge || typeof bridge.manifest !== 'function') return { ok: false, reason: 'BRIDGE_UNAVAILABLE' };
    let m;
    try { m = bridge.manifest(); } catch (err) { return { ok: false, reason: 'BRIDGE_UNAVAILABLE' }; }
    if (!m || typeof m !== 'object' || typeof m.bridgeVersion !== 'string' || typeof m.documentServerVersion !== 'string' || typeof m.patchVersion !== 'string' || !Array.isArray(m.capabilities)) return { ok: false, reason: 'MANIFEST_MALFORMED' };
    if (Number(m.bridgeVersion.split('.')[0]) !== ${BRIDGE_MAJOR}) return { ok: false, reason: 'BRIDGE_VERSION_MISMATCH' };
    const accepted = (Array.isArray(expectedRuntime) ? expectedRuntime : [expectedRuntime]).filter(e => e && typeof e === 'object');
    if (!accepted.some(e => m.documentServerVersion === e.documentServerVersion)) return { ok: false, reason: 'RUNTIME_VERSION_MISMATCH' };
    if (!accepted.some(e => m.documentServerVersion === e.documentServerVersion && m.patchVersion === e.patchVersion)) return { ok: false, reason: 'PATCH_VERSION_MISMATCH' };
    const named = m.capabilities.filter(c => c && c.id === capabilityId);
    if (named.length === 0) return { ok: false, reason: 'CAPABILITY_MISSING' };
    const versioned = named.filter(c => c.version === capabilityVersion);
    if (versioned.length === 0) return { ok: false, reason: 'CAPABILITY_VERSION_MISMATCH' };
    const cap = versioned.filter(c => c.kind === 'RUNTIME_HYDRATION' && c.mutation === 'EPHEMERAL_VIEW_ONLY');
    if (cap.length !== 1 || typeof bridge.hydrate !== 'function') return { ok: false, reason: 'CAPABILITY_MISSING' };
    let r;
    try { r = bridge.hydrate(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return { ok: false, reason: 'UNEXPECTED_SHAPE' };
    const keys = Object.keys(r).sort().join(',');
    if (r.ok === true) return keys === 'ok,value' && r.value && typeof r.value === 'object' && Object.keys(r.value).join(',') === 'modelReady' && r.value.modelReady === true ? { ok: true } : { ok: false, reason: 'UNEXPECTED_SHAPE' };
    return keys === 'ok,reason' && typeof r.reason === 'string' && r.reason ? { ok: false, reason: 'BRIDGE:' + r.reason } : { ok: false, reason: 'UNEXPECTED_SHAPE' };
  };
`;

/**
 * M11.5a.4 (owner GO the owner, owner channel, internal tracker): the FIRST Bridge WRITE the product calls -- B05-WRITE
 * (align.indent / align.shrink). Served only on /6 through the bridge's own write() entry; read() / hydrate() refuse it.
 */
const BRIDGE_WRITES = Object.freeze({
  ALIGN_EXT_WRITE: Object.freeze({ id: 'range.alignmentExt.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // M11.5b.4: B10-WRITE (the eight print/page settings, one per call), served only on /7
  PRINT_SETTINGS_WRITE: Object.freeze({ id: 'sheet.printSettings.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #354/#355: headerMargin / footerMargin / pageOrder (Layout history 16-18), one per call, served only on /21
  PRINT_SETTINGS_WRITE_V2: Object.freeze({ id: 'sheet.printSettings.write/v2', version: 2, kind: 'WRITE', mutation: 'TARGETED' }),
  // M11.5c.4: B03-WRITE (one worksheet copy, appended last; its own receipt shape, parsed by the driver's B03 client), only /8
  WORKSHEET_COPY_WRITE: Object.freeze({ id: 'worksheet.copy/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // M11.5d.4: B18-WRITE (one paragraph's numbering removed; its own receipt shape, parsed by the B18 client), only word /2
  PARAGRAPH_NUMBERING_REMOVE_WRITE: Object.freeze({ id: 'docx.paragraph.numbering.remove/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #292 S4: one style's next / linked style (both sides of a link), by style NAME; its own receipt shape, parsed by the S4 client; only word /4
  STYLE_NEXT_LINK_WRITE: Object.freeze({ id: 'docx.style.nextLink.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #507 U19: the companion clear of one style's next / linked style, by style NAME only (no target) -- 'link' clears BOTH
  // sides (the partner resolved internally by id via doc.GetAllStyles(), never a caller-supplied name); its own receipt shape,
  // parsed by the S19 client; only word /19
  STYLE_NEXT_LINK_CLEAR_WRITE: Object.freeze({ id: 'docx.style.nextLink.clear/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #293 L7: one list moved to its own copy of a shared definition (every member, label-preserving isolation only); its own receipt
  // shape, parsed by the L7 client; only word /5
  LIST_DETACH_WRITE: Object.freeze({ id: 'docx.numbering.listDetach.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // X-O05/3 (internal tracker; reviewed and accepted): a BAR chart's own gapWidth/overlap, written
  // through the internal setGapWidth()/setOverlap() METHODS -- a direct assignment to the data
  // field chart.bar.gapOverlap.read/v1 reads APPEARS to apply in-session but does NOT survive a
  // reopen (PRE-DEPLOY LIVE, internal tracker); the setter is the SAME path X-O05/1's own
  // measurement found persisting. No public setter exists. Served only on /12.
  GAP_OVERLAP_WRITE: Object.freeze({ id: 'chart.bar.gapOverlap.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // X-O05/3: a chart series' own c:order index, written through the SAME internal series object
  // chart.series.order.read/v1 reads (its own getOrder()) -- the internal setOrder() method,
  // never a data field (unlike gapOverlap above: an internal METHOD exists for this one, X-O05/1
  // LIVE VERIFIED). Served only on /12.
  SERIES_ORDER_WRITE: Object.freeze({ id: 'chart.series.order.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // X-O07/2 (internal tracker; X-O07/1 LIVE MEASURED and reviewed): deletes the WHOLE chart
  // drawing through the internal deleteDrawingBase() METHOD (api.Chart, no-arg) -- the public
  // chart API has no delete method of its own (the X-O07 reflection probe found only
  // series-level RemoveSeria). The handler's own name-lookup is STRICTER than every other
  // chart.* handler: zero matches refuses chart-not-found, more than one refuses
  // chart-name-ambiguous (never guesses on an irreversible operation). Served only on /13.
  CHART_DELETE_WRITE: Object.freeze({ id: 'chart.drawing.delete.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // X-O05/5-C (internal tracker; X-O05/5-B round 7b+8d LIVE MEASURED and reviewed): a chart
  // series' own marker symbol/size, written through the internal `marker.setSymbol(token)` /
  // `marker.setNoneMarker()` / `marker.setSize(n)` methods -- the SAME `series.marker` sub-object
  // MARKER_STYLE_READ above already reads fill/outline off; symbol/size are DIFFERENT fields on
  // that same object, never readable back through MARKER_STYLE_READ (no getter for either exists,
  // X-O04/10's own exhaustive enumeration). Receipt: { applied: [...] }. Served only on /15.
  MARKER_WRITE: Object.freeze({ id: 'chart.series.marker.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // X-O05/5-C (internal tracker; X-O05/5-B round 8k/8m/8o/8q LIVE MEASURED and reviewed): a chart
  // series' own line dash/smooth. smooth: series.setSmooth(bool) unconditionally. dash: a
  // BRAND-NEW, standalone AscFormat.CLn(), seeded from the EXISTING line's own w/Fill fields when
  // present (never guessed), attached via the series' EXISTING spPr's own setLn when one exists
  // (R8o fix: never replaces an existing spPr, preserving the series' own fill/effects), or a
  // brand-new CSpPr when none exists yet. Receipt on a successful dash write: { applied: ['dash'],
  // widthSource, fillSource } -- the LAST two ('preserved'|'fallback') are an R8q addition
  // (internal tracker, the round 8p LIVE probe's own review) naming WHICH of the two seeding
  // paths fired; neither is ever readable back (no getter for the line's own width/fill exists
  // on the public or `markerStyle`-read internal surface). Served only on /15.
  LINE_STYLE_WRITE: Object.freeze({ id: 'chart.series.lineStyle.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #332-#335 (Bridge /19; design docs/DS-9.3.5-BRIDGE19-TABLE-WRITE-DESIGN.md): ONE property of ONE Excel Table per call (style |
  // flag | totalsRow | name | ref), through the editor's own table actions (asc_changeAutoFilter / asc_changeFormatTableInfo /
  // asc_changeDisplayNameTable / asc_changeTableRange) -- the public API has no table setter (PUBLIC-FIRST probe, 23/23 unchanged).
  // Its own receipt { applied: [property], table, observed }, parsed by __eoBridgeTableWrite. Served only on /19.
  TABLE_WRITE: Object.freeze({ id: 'sheet.table.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #338-#342 (Bridge /22; design docs/DS-9.3.5-BRIDGE22-SHEET-PROTECTION-WRITE-DESIGN.md): PASSWORDLESS sheet protect / unprotect
  // with the 15 forbids flags (the exact mirror of PROTECTION_READ), and the xf locked / hidden of a bounded range of an UNPROTECTED
  // sheet. Their own receipt { applied } | { applied: [], satisfied: true }, parsed by __eoBridgeProtectionWrite. Served only on /22.
  PROTECTION_WRITE: Object.freeze({ id: 'sheet.protection.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  CELL_PROTECTION_WRITE: Object.freeze({ id: 'sheet.cellProtection.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #338-#342 remainder (Bridge /24; design docs/DS-9.3.5-BRIDGE24-WORKBOOK-PROTECTION-DESIGN.md "W3"): PASSWORDLESS
  // workbook-level structure lock on/off (lockStructure only -- no password member ever touched). Its own receipt
  // { applied } | { applied: [], satisfied: true }, parsed by __eoBridgeWorkbookProtectionWrite. Served only on /24.
  WORKBOOK_PROTECTION_WRITE: Object.freeze({ id: 'workbook.protection.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #346 AUTO-REPAIR Egyseg 2 (design docs/GH346-DPT-AUTO-REPAIR-DESIGN-20261104.md Dontesi pont 2):
  // idx-based (never array-position-based) dataPoint fill/outline normalisation -- collects every
  // stored dPt at the requested idx, keeps the first (document order, the renderer's own
  // first-match-wins tie-break) and removes the rest via the internal, History-tracked
  // CSeriesBase.prototype.removeDPt(pos); a gap (no entry at idx) with explicit formatting creates one
  // via AscFormat.CDPt + setIdx + s.addDPt (idx-based, never the position-based dPt[point] the
  // engine's own public setter uses -- GH #346's own root cause). Its own receipt shape
  // { outcome: NORMALIZED|WRITTEN|SATISFIED, removed, before:{count,effective}, after:{count,effective} }
  // -- NOT the generic { applied } shape BRIDGE_WRITE_CLIENT_SRC's own __eoBridgeWrite expects, hence the
  // dedicated BRIDGE_DATA_POINT_STYLE_WRITE_CLIENT_SRC client below (the SAME reason
  // BRIDGE_CHART_DELETE_WRITE_CLIENT_SRC / BRIDGE_COPY_WRITE_CLIENT_SRC each exist for their own
  // custom receipt shapes). Served only on the /27 candidate (XLSX_B29_BRIDGE_WRITE_RUNTIME_IDS,
  // core/runtime-identity.cjs + adapters/xlsx/runtime.cjs, landed GH #346 unit 2, `fbb08b5b`).
  DATA_POINT_STYLE_WRITE: Object.freeze({ id: 'chart.series.dataPoint.style.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #378 U2b-2 (word /6 ONLY, rev6-candidate): one hyperlink per call, removed through the editor's own
  // CDocument.prototype.RemoveHyperlink -- the U2b-1 LIVE probe (test/live/docx-gh378-remove-link-probe.live.cjs)
  // measured this is NOT reachable from the public Api surface (every round: {ok:false, stage:'no-engine-method'}). The handler
  // resolves BOTH the paragraph (selector text, exact) and the hyperlink (matchText against its OWN displayed
  // text, or the sole hyperlink when omitted) itself; children nested inside the removed hyperlink (a footnote-
  // reference run, or a full comment-anchor triple) survive unwrapped, same position, same order -- offline
  // contract test/static/docx-gh378-hyperlink-remove-bridge-handler.test.cjs. Its own receipt shape (no `before`,
  // unlike STYLE_NEXT_LINK_WRITE/NUMBERING_REMOVE_WRITE above), parsed by __eoBridgeHyperlinkRemove.
  HYPERLINK_REMOVE_WRITE: Object.freeze({ id: 'docx.hyperlink.remove.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #470 (Track Changes 3/10; word /8 ONLY, rev8-candidate):
  // accepts or rejects ONE pending tracked change through the editor's own internal
  // CDocument.prototype.AcceptRevisionChange/RejectRevisionChange (ApiDocument has no public per-
  // change method -- GH #394 U1's own LIVE finding, already landed). The target is located by
  // re-deriving uniqueness directly against the live document (author+type+value+date+
  // reviewedElement, matched in doc.GetReviewReport()), never by parsing the caller's #469-derived
  // identifier (which this capability does not receive). Covers BOTH accept_change (#470) and
  // reject_change (#471) -- one capability id, an `action` field selects the method. Offline
  // contract test/static/docx-gh470-revision-single-write-bridge-handler.test.cjs.
  REVISION_SINGLE_WRITE: Object.freeze({ id: 'docx.revision.single.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #485 U3 Unit C (parent #467/#485, owner-authorized): a group-shape child
  // image's own size, resolved by { text, ordinal, groupChildIndex } -- reached via
  // private_GetImpl()/.Drawing -> spTree[groupChildIndex] (no public Builder path exists on a
  // group's children at all).
  GROUP_CHILD_IMAGE_RESIZE_WRITE: Object.freeze({ id: 'docx.groupChild.image.resize.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #485 U3 Unit C follow-up: a group-shape child image's own MEDIA, same addressing as the
  // resize capability above. MEASURED (a raw raster-id-production probe reusing the U1 group
  // fixture, LIVE on prod DS /7): Api.CreateImage(source, w, h)'s returned raw impl carries
  // `source` itself, unchanged, as blipFill.RasterImageId -- a usable setRasterImageId value,
  // confirmed by a forceSave + fresh reopen (the stored child's own media resolved to the new
  // image's own bytes, sibling untouched).
  GROUP_CHILD_IMAGE_REPLACE_WRITE: Object.freeze({ id: 'docx.groupChild.image.replace.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #479 U11.2c-B: the tracked hyperlink removal (rev10b-candidate/build-rev10b.py), word /10 ONLY -- the measured reversible sibling technique (a tracked insertion of the plain text outside the
  // wrapper + a tracked deletion of the wrapper runs) reaches engine-internal run members, so it lives in the Bridge. It REQUIRES track mode ON (the caller's tracked bracket sets it).
  HYPERLINK_REMOVE_TRACKED_WRITE: Object.freeze({ id: 'docx.hyperlink.remove.tracked.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #479 U11.2c-A: the tracked hyperlink ADD (the same rev10b block): the measured reversible tracked-replace technique (a tracked deletion of the paragraph text, a new linked run, the compiled run properties
  // restored with the track flag off, the explicit insertion mark) reaches engine-internal members (the logic document, its Controller, the raw runs), so it lives in the Bridge. REQUIRES track mode ON.
  HYPERLINK_ADD_TRACKED_WRITE: Object.freeze({ id: 'docx.hyperlink.add.tracked.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #481 U2 (parent #370): footnote/endnote numbering write (numFmt/numStart/numRestart/pos),
  // section OR document scope -- the measured technique (GH #481 U1-U1d, LIVE on prod DS /7, landed
  // 0fbe0b13): section scope calls the section's own raw object's SetFootnote*/SetEndnote* setters
  // directly; document scope mutates the plain-data CAscFootnotePr/CAscEndnotePr sample returned by
  // Get{Footnote,Endnote}Pr() and calls Set{Footnote,Endnote}Pr(sample, true) -- the second argument
  // is the measured "apply to every section" mechanism (it lands as a per-section override on every
  // section; the engine never writes settings.xml for this). This reaches ENGINE-INTERNAL members
  // (private_GetImpl(), with no public Builder path on either axis -- GH #412 LIVE CONFIRMED: zero
  // public footnote/endnote-numbering method on ApiDocument/ApiSection, read or write, at either
  // level), so it lives in the Bridge.
  NOTES_NUMBERING_WRITE: Object.freeze({ id: 'docx.notes.numbering.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #488 U2 (parent #370/#426): one image's own docPr alt/title -- the measured technique
  // (GH #488 U1 v5/v6, LIVE prod DS /7): the raw image's own parent.docPr
  // chain's own setDescr/setTitle, confirmed persisting independently of every other image. No
  // public setter exists on ApiDrawing for either field (GH #426 U1 LIVE CONFIRMED), so it lives
  // in the Bridge, on word /11.
  IMAGE_ALTTITLE_WRITE: Object.freeze({ id: 'docx.image.docPr.altTitle.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  TABLE_EXACT_HEIGHT_WRITE: Object.freeze({ id: 'docx.table.row.exactHeight.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  GRID_SYNC_WRITE: Object.freeze({ id: 'docx.table.grid.sync.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  CHART_SERIES_MARKER_WRITE: Object.freeze({ id: 'docx.chart.series.marker.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #443 U2 (parent #370; owner decision, direct-internal-guard, 2026-10-08 point 7:
  // "direct internal engine calls FORBIDDEN in product code" -- the SAME GH #370 owner GO every
  // other word /11 capability above already cites, applied here after a direct-internal-guard RED
  // hit on a private_GetImpl use in shape-edit.cjs). One shape's line headEnd/tailEnd -- the
  // measured technique (a LIVE probe round, prod DS): the shape's OWN raw spPr.ln (private_GetImpl(),
  // NEVER shape.GetLine()'s computed pen, which is PROVEN not to persist), duplicated (or built
  // fresh off the existing pen's own constructor when spPr.ln is null), with a FRESH
  // AscFormat.EndArrow instance (type/w/len set from a GH #443 U3 LIVE-measured code table: type
  // none0/arrow1/diamond2/oval3/stealth4/triangle5, size lg0/med1/sm2 -- neither alphabetical nor
  // increasing, never guessed) via setHeadEnd/setTailEnd, written back via spPr.setLn. No public setter exists
  // for either field (the SAME "arrowhead-not-supported-no-engine-setter" GH #443 U1 already measured), so it
  // lives in the Bridge, on word /12.
  LINE_ENDS_WRITE: Object.freeze({ id: 'docx.shape.lineEnds.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #453 "B" (parent #370; owner decision, direct-internal-guard, 2026-10-08 point 7: the SAME
  // GO every other word /11+ capability above cites). One LINE chart's CHART-TYPE level group
  // marker switch (the stored c:lineChart/c:marker attribute) -- ONE level above the per-series
  // marker object CHART_SERIES_MARKER_WRITE above already reaches (chart->plotArea->charts[0],
  // stopped BEFORE the .series step). The measured technique (a LIVE probe round, prod DS, GH #453
  // "B"): a NAMED scan (/marker/i) on that chart-TYPE object found three candidates (`marker` own
  // boolean; `setMarker`/`setMarkerValue`/`isMarkerChart` proto methods); the verdict was never
  // "the obviously-named one must be it" -- every own BOOLEAN property was diffed before/after
  // calling EACH candidate, and `setMarker(show)` is the ONE that changed `marker` as a direct
  // result (the other two changed nothing when called). ONLY a `lineNormal` chart is accepted
  // (GetChartType()) -- a scatter plot carries NO group-level c:marker element at all
  // (chart-stored-xml.cjs's own TYPE_TAG), and no other chart kind has been measured. No public
  // setter exists for this switch at all (chart-format.cjs's own prior finding: "the engine has
  // no setter for it either"), so it lives in the Bridge, on word /13.
  LINECHART_SHOWMARKER_WRITE: Object.freeze({ id: 'docx.chart.lineChart.showMarker.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #466 U1-G8: ONE table row's cantSplit flag (the stored w:trPr/w:cantSplit), addressed { table: 0-based doc.GetAllTables() index, row: 0-based GetRow() index }. The measured technique (LIVE probe, prod DS): the row's ENGINE
  // object's own row-properties holder is mutated IN PLACE and applied through the engine row's own property setter (measured in the LIVE probe); the public row object's OWN property copy is in-session only and is never stored. No public setter exists, so it lives in the Bridge, on word /13.
  TABLE_ROW_CANTSPLIT_WRITE: Object.freeze({ id: 'docx.table.row.cantSplit.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #466 U1-G12: ONE section's stale <w:col> children (the old unequal layout's, left behind by SetEqualColumns), addressed { section: 0-based doc.GetSections() index }. LIVE-measured technique (the stale-columns technique probe, prod DS): the section's raw
  // object's own columns-clear setter (called with an empty list) is the ONE candidate that persists (K1 CLEARED_CLEAN; the nested Columns.Cols = [] write does not reach the saved package). Hard gate: only an EQUAL-width section is touched (columns-not-equal otherwise). Word /13.
  SECTION_COLUMNS_CLEARSTALE_WRITE: Object.freeze({ id: 'docx.section.columns.clearStale.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #424 WRITE: ONE section's page-number FORMAT (the stored <w:pgNumType w:fmt="...">) and/or its restart value CLEARED so numbering continues from the previous section (removes the stored
  // w:start attribute), addressed { section: 0-based doc.GetSections() index }. Neither has a public setter path (the public ApiSection surface was scanned and found empty for both -- the public
  // SetStartPageNumber only ever stores a literal restart number, never "no restart stated"). Word /14.
  PAGENUMBERING_WRITE: Object.freeze({ id: 'docx.section.pageNumbering.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #453 C U2: the chart VALUE-axis scale (min / max / majorUnit / minorUnit), addressed { chartIndex: 0-based doc.GetAllCharts() index, axis: 'val' }. GH #453 C technique probe (prod DS, 10/10 STORED): the chart-type element is a CBarChart / CLineChart,
  // the value axis a CValAx under the plot area, its scaling a CScaling -- scaling.setMin / setMax and axis.setMajorUnit / setMinorUnit persist to c:valAx/c:scaling/c:min|c:max and c:majorUnit|c:minorUnit. Word /16.
  CHART_AXISSCALE_WRITE: Object.freeze({ id: 'docx.chart.axisScale.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #453 C U2: the clustered-column group gap (c:gapWidth) and overlap (c:overlap), addressed { chartIndex }. CBarChart.setGapWidth / setOverlap (setGapDepth is never called). Word /16.
  CHART_BARGAP_WRITE: Object.freeze({ id: 'docx.chart.barGap.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #441 U-AF2: a text box's autofit mode (none/shrinkText/
  // resizeShape -> noAutofit/normAutofit/spAutoFit) via the shape's own raw
  // rawShape.setTextFitType(<AscFormat.text_fit_*>), the enum value resolved BY NAME at call
  // time (AF1 v3 LIVE scan: text_fit_No=0/text_fit_Auto=1/text_fit_NormAuto=2), never a
  // hardcoded number -- a literal string argument (v1-v2) was silently dropped by the engine
  // (AF1 v2 LIVE). No public setter exists for this field (set_textbox_layout's insets/
  // verticalAlign both use the public SetPaddings/SetVerticalTextAlign -- autofit has no
  // analogue there), so it lives in the Bridge, on word /17.
  TEXTBOX_AUTOFIT_WRITE: Object.freeze({ id: 'docx.shape.textbox.autofit.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
  // GH #453 D U2: the chart DATA (series values / series names / category labels) written through the public ApiChart setters, then the EMBEDDED WORKBOOK rebuilt from that cache with ONE chart-space getXLSXFromCache() / setXLSX(<its return>) pair, addressed
  // { chartIndex: 0-based doc.GetAllCharts() index } (GH #453 D technique probe, prod DS, P4 route (c): the saved cache AND the saved workbook cell agree, 6/6). Length gate refuses, never resizes. Word /18.
  CHART_DATA_WRITE: Object.freeze({ id: 'docx.chart.data.write/v1', version: 1, kind: 'WRITE', mutation: 'TARGETED' }),
});

/**
 * The write client, included ONLY in a body that writes B05 (a read-only query stays byte-identical). Two steps:
 *   __eoBridgeWriteGate(capabilityId, capabilityVersion, expectedRuntime) -> { ok: true, bridge } | { ok: false, reason }
 *     the same fail-closed gates in the same order as __eoBridgeRead, then the advertised entry must be kind WRITE +
 *     mutation TARGETED and the bridge must expose write(). Called ONCE, before any mutation of the command.
 *   __eoBridgeWrite(bridge, capabilityId, args, requested) -> { ok: true } | { ok: false, reason, uncertain?, partial?, applied? }
 *     ONE write() call. Success is exactly { ok: true, value: { applied } } with `applied` equal to `requested` (the
 *     requested keys in bridge order); a refusal is { ok: false, reason } or { ok: false, reason, partial, applied }.
 *     Anything else -> UNEXPECTED_SHAPE (uncertain). The receipt never verifies anything: the caller re-reads.
 * No fallback to a direct internal call exists here or in the driver.
 */
const BRIDGE_WRITE_CLIENT_SRC = `
  const __eoBridgeWriteGate = (capabilityId, capabilityVersion, expectedRuntime) => {
    let bridge;
    try { bridge = typeof Api.GetEuroOfficeBridge === 'function' ? Api.GetEuroOfficeBridge() : null; } catch (err) { bridge = null; }
    if (!bridge || typeof bridge.manifest !== 'function') return { ok: false, reason: 'BRIDGE_UNAVAILABLE' };
    let m;
    try { m = bridge.manifest(); } catch (err) { return { ok: false, reason: 'BRIDGE_UNAVAILABLE' }; }
    if (!m || typeof m !== 'object' || typeof m.bridgeVersion !== 'string' || typeof m.documentServerVersion !== 'string' || typeof m.patchVersion !== 'string' || !Array.isArray(m.capabilities)) return { ok: false, reason: 'MANIFEST_MALFORMED' };
    if (Number(m.bridgeVersion.split('.')[0]) !== ${BRIDGE_MAJOR}) return { ok: false, reason: 'BRIDGE_VERSION_MISMATCH' };
    const accepted = (Array.isArray(expectedRuntime) ? expectedRuntime : [expectedRuntime]).filter(e => e && typeof e === 'object');
    if (!accepted.some(e => m.documentServerVersion === e.documentServerVersion)) return { ok: false, reason: 'RUNTIME_VERSION_MISMATCH' };
    if (!accepted.some(e => m.documentServerVersion === e.documentServerVersion && m.patchVersion === e.patchVersion)) return { ok: false, reason: 'PATCH_VERSION_MISMATCH' };
    const named = m.capabilities.filter(c => c && c.id === capabilityId);
    if (named.length === 0) return { ok: false, reason: 'CAPABILITY_MISSING' };
    const versioned = named.filter(c => c.version === capabilityVersion);
    if (versioned.length === 0) return { ok: false, reason: 'CAPABILITY_VERSION_MISMATCH' };
    const cap = versioned.filter(c => c.kind === 'WRITE' && c.mutation === 'TARGETED');
    if (cap.length !== 1) return { ok: false, reason: 'CAPABILITY_KIND_MISMATCH' };
    if (typeof bridge.write !== 'function') return { ok: false, reason: 'CAPABILITY_MISSING' };
    return { ok: true, bridge };
  };
  const __eoBridgeWrite = (bridge, capabilityId, args, requested) => {
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
    const keys = Object.keys(r).sort().join(',');
    if (r.ok === true) {
      const v = r.value;
      const shaped = keys === 'ok,value' && v && typeof v === 'object' && Object.keys(v).join(',') === 'applied' && Array.isArray(v.applied) && v.applied.join(',') === requested.join(',');
      return shaped ? { ok: true } : { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
    }
    if (typeof r.reason !== 'string' || !r.reason) return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
    if (keys === 'ok,reason') return { ok: false, reason: 'BRIDGE:' + r.reason };
    if (keys === 'applied,ok,partial,reason' && typeof r.partial === 'boolean' && Array.isArray(r.applied)) return { ok: false, reason: 'BRIDGE:' + r.reason, partial: r.partial, applied: r.applied.slice() };
    return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
  };
`;

/**
 * X-O05/5-C (internal tracker; X-O05/5-B round 8q LIVE MEASURED and reviewed): the
 * marker.write/v1 / lineStyle.write/v1 write client, included ONLY in a set_chart_style body
 * that writes `markerSymbol`/`lineStyle` (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeSeriesStyleWrite(bridge, capabilityId, args, requested) -> { ok: true, widthSource?, fillSource? }
 *     | { ok: false, reason, uncertain?, partial?, applied? }
 *     ONE write() call. A DELIBERATE widening of __eoBridgeWrite's own strict
 *     `Object.keys(v).join(',') === 'applied'` shape check above: lineStyle.write/v1's own dash
 *     receipt carries TWO additional, OPTIONAL string fields on success (`widthSource`,
 *     `fillSource`, R8q -- naming which of the two width/fill seeding paths fired, the round 8p
 *     LIVE probe's own review) that marker.write/v1's plain `{applied}` receipt never has; both
 *     are forwarded on success (undefined when absent), never themselves verified --
 *     the caller re-reads, same as every other Bridge write here. __eoBridgeWrite itself is
 *     UNCHANGED (every other capability through it keeps the exact-`applied`-only check); this is
 *     the ONE place that tolerates the two named extra keys, and only when present AND a string.
 */
const SERIES_STYLE_WRITE_RECEIPT_EXTRA_KEYS = Object.freeze(['widthSource', 'fillSource']);
const BRIDGE_SERIES_STYLE_WRITE_CLIENT_SRC = `
  const __eoBridgeSeriesStyleWrite = (bridge, capabilityId, args, requested) => {
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
    const keys = Object.keys(r).sort().join(',');
    if (r.ok === true) {
      const v = r.value;
      const extra = ${JSON.stringify(SERIES_STYLE_WRITE_RECEIPT_EXTRA_KEYS)};
      const vkeys = v && typeof v === 'object' ? Object.keys(v) : [];
      const onlyKnown = vkeys.every(k => k === 'applied' || extra.indexOf(k) !== -1);
      const extraTypeOk = extra.every(k => !Object.prototype.hasOwnProperty.call(v || {}, k) || typeof v[k] === 'string');
      const shaped = keys === 'ok,value' && v && typeof v === 'object' && Array.isArray(v.applied) && v.applied.join(',') === requested.join(',') && onlyKnown && extraTypeOk;
      if (!shaped) return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
      const out = { ok: true };
      extra.forEach(k => { if (typeof v[k] === 'string') out[k] = v[k]; });
      return out;
    }
    if (typeof r.reason !== 'string' || !r.reason) return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
    if (keys === 'ok,reason') return { ok: false, reason: 'BRIDGE:' + r.reason };
    if (keys === 'applied,ok,partial,reason' && typeof r.partial === 'boolean' && Array.isArray(r.applied)) return { ok: false, reason: 'BRIDGE:' + r.reason, partial: r.partial, applied: r.applied.slice() };
    return { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true };
  };
`;

/**
 * M11.5c.4: the B03 copy write client, included ONLY in a copy_sheet body (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeCopyWrite(bridge, capabilityId, args) -> { ok: true, index } | { ok: false, reason, uncertain, mutation, before?, after?, errors? }
 *     ONE write() call. worksheet.copy/v1 has its own receipt: success is exactly { ok: true, value: { applied: ['copy'],
 *     name, index } } with name === args.name. A refusal the capability makes BEFORE its copy call (an explicit allowlist
 *     of the /8 handler's own pre-call reasons) -> mutation NONE; ANY other reason (copy-threw / copy-error /
 *     copy-not-observed / copy-unexpected, or an unknown one) -> uncertain, mutation UNKNOWN: the copy may exist (maintainer
 *     #ref, #ref: fail-closed). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_COPY_WRITE_CLIENT_SRC = `
  const __eoBridgeCopyWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,index,name'
        && Array.isArray(v.applied) && v.applied.join(',') === 'copy' && v.name === args.name && typeof v.index === 'number';
      return shaped ? { ok: true, index: v.index } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    // ALLOWLIST of the /8 handler's own refusals made BEFORE its copy call (: fail-closed); EVERY other reason
    // -- the known after-call ones and any a later revision adds -- is uncertain, mutation UNKNOWN
    const PRE = ['bad-args', 'unsupported-property', 'invalid-name', 'editor-missing', 'edit-not-allowed', 'workbook-locked', 'workbook-protected', 'name-taken', 'source-not-found', 'source-ambiguous'];
    const pre = PRE.indexOf(r.reason) >= 0 || /^(asc_copyWorksheet|asc_getWorksheetsCount|asc_getWorksheetName|asc_isProtectedWorkbook|asc_registerCallback|asc_unregisterCallback|canEdit)-missing$/.test(r.reason);
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN', before: r.before || null, after: r.after || null, errors: r.errors || null };
  };
`;

/**
 * X-O07/3: the chart-delete write client, included ONLY in a delete_chart body (after
 * BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeChartDeleteWrite(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. chart.drawing.delete.write/v1 has its own receipt (X-O07/2 LIVE
 *     MEASURED): success is exactly { ok: true, value: { deleted: true } } -- NOT the generic
 *     { applied: [requested keys] } shape __eoBridgeWrite expects (there is no "requested
 *     property" for a whole-chart delete), hence this dedicated client, the SAME reason
 *     __eoBridgeCopyWrite above exists for worksheet.copy/v1's own receipt shape. A refusal the
 *     handler makes BEFORE its deleteDrawingBase() call (an explicit allowlist of the handler's
 *     own pre-call reasons: bad-args, unsupported-property, sheet-not-found, charts-threw,
 *     chart-not-found, chart-name-ambiguous, deletedrawingbase-missing) -> mutation NONE; the one
 *     reason the call ITSELF can throw (deletedrawingbase-threw) -> uncertain, mutation UNKNOWN
 *     (fail-closed: the deletion may have partially happened). A malformed receipt ->
 *     UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads (classify()'s own fresh
 *     chartReads loop, the same path rename_chart/move_chart already rely on).
 */
const BRIDGE_CHART_DELETE_WRITE_CLIENT_SRC = `
  const __eoBridgeChartDeleteWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'deleted' && v.deleted === true;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    // ALLOWLIST of the /13 handler's own refusals made BEFORE its deleteDrawingBase() call
    // (X-O07/2's own reasons list, fail-closed); the one AFTER-call reason
    // (deletedrawingbase-threw) and any a later revision adds are uncertain, mutation UNKNOWN.
    const PRE = ['bad-args', 'unsupported-property', 'sheet-not-found', 'charts-threw', 'chart-not-found', 'chart-name-ambiguous', 'deletedrawingbase-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #346 AUTO-REPAIR Egyseg 2/3: the chart.series.dataPoint.style.write/v1 write client, included
 * ONLY in a set_chart_style body that writes the `dataPoint` target (after BRIDGE_WRITE_CLIENT_SRC,
 * whose gate it uses). Its own receipt shape (build-rev27.py's own DPT_WRITE_IMPL, "MEGVALOSITAS 2"):
 *   success:  { ok: true, value: { outcome: NORMALIZED|WRITTEN|SATISFIED, removed, before:{count,
 *              effective}, after:{count,effective} } }
 *   failure:  EITHER { ok: false, reason } (the handler's own _DPT_WRITE_LOOKUP guards and the
 *             xlsx-datapoint-duplicate-unresolvable:<prop> check -- all BEFORE `before` is even
 *             computed, so none carry it) OR { ok: false, reason, before, removed } (every PREFLIGHT
 *             refusal and every MUTATE-phase one, build-rev27.py's own two comment blocks) -- NOT the
 *             generic { applied } shape __eoBridgeWrite expects, hence this dedicated client (the SAME
 *             reason __eoBridgeChartDeleteWrite / __eoBridgeCopyWrite above each exist for their own
 *             custom receipt shapes).
 *   __eoBridgeDataPointStyleWrite(bridge, capabilityId, args) -> { ok: true, outcome, removed, before,
 *     after } | { ok: false, reason, uncertain, mutation, before?, removed? }
 *     mutation NONE for every reason the handler's own preflight-before-mutate ordering (build-rev27.py
 *     "4b. ELOSZOR ELLENORIZ, AZTAN MUTAL") guarantees runs before any removeDPt/addDPt/setFill/setLn
 *     call -- i.e. every reason EXCEPT the six the handler can itself throw strictly AFTER that point
 *     (removedpt-threw / setidx-threw / adddpt-threw / setsppr-threw / setfill-threw / setln-threw,
 *     the "MUTATE:" comment's own boundary in DPT_WRITE_IMPL) -- UNCERTAIN_AFTER_MUTATE_START below;
 *     those six are uncertain, mutation UNKNOWN (fail-closed: the dedup/gap-fill may have partially
 *     happened). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller
 *     re-reads (classifyStyle's own fresh chart.series.style.read/v1 read-and-compare, the SAME path
 *     marker/gridlines/gapOverlap/seriesOrder already rely on for their own bridge-backed targets).
 */
const DATA_POINT_STYLE_WRITE_UNCERTAIN_AFTER_MUTATE_START = Object.freeze(['removedpt-threw', 'setidx-threw', 'adddpt-threw', 'setsppr-threw', 'setfill-threw', 'setln-threw']);
const BRIDGE_DATA_POINT_STYLE_WRITE_CLIENT_SRC = `
  const __eoBridgeDataPointStyleWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    const OUTCOMES = ['NORMALIZED', 'WRITTEN', 'SATISFIED'];
    const countedOk = x => x && typeof x === 'object' && Object.keys(x).sort().join(',') === 'count,effective' && typeof x.count === 'number';
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object'
        && Object.keys(v).sort().join(',') === 'after,before,outcome,removed'
        && OUTCOMES.indexOf(v.outcome) !== -1 && typeof v.removed === 'number' && v.removed >= 0
        && countedOk(v.before) && countedOk(v.after);
      return shaped ? { ok: true, outcome: v.outcome, removed: v.removed, before: v.before, after: v.after } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const uncertain = ${JSON.stringify(DATA_POINT_STYLE_WRITE_UNCERTAIN_AFTER_MUTATE_START)}.indexOf(r.reason) !== -1;
    const keys = Object.keys(r).sort().join(',');
    if (keys === 'ok,reason') return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain, mutation: uncertain ? 'UNKNOWN' : 'NONE' };
    if (keys === 'before,ok,reason,removed' && countedOk(r.before) && typeof r.removed === 'number') {
      return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain, mutation: uncertain ? 'UNKNOWN' : 'NONE', before: r.before, removed: r.removed };
    }
    return odd;
  };
`;

/**
 * M11.5d.4: the B18 numbering-removal write client, included ONLY in a list body that removes numbering (after
 * BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeNumberingRemove(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['numbering-removed'], before: { level, numId } } }
 *     with before.level === args.level. A refusal the word /2 handler makes BEFORE its RemoveNumPr call (an explicit
 *     allowlist) -> mutation NONE; ANY other reason (remove-threw / remove-not-observed, or an unknown one) -> uncertain,
 *     mutation UNKNOWN. A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads (a
 *     removed numbering on a retry is SATISFIED from the fresh read, never a second write).
 */
const BRIDGE_NUMBERING_REMOVE_WRITE_CLIENT_SRC = `
  const __eoBridgeNumberingRemove = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const b = v && v.before;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,before'
        && Array.isArray(v.applied) && v.applied.join(',') === 'numbering-removed' && b && typeof b === 'object' && b.level === args.level;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    // the handler's own refusals BEFORE its removal call; '<routine>-missing' is its routine-presence check (also pre-call)
    const PRE = ['bad-args', 'unsupported-property', 'invalid-level', 'document-unavailable', 'search-threw', 'target-not-found', 'target-ambiguous', 'paragraph-unreadable', 'no-GetNumbering', 'not-numbered', 'level-mismatch'];
    const pre = PRE.indexOf(r.reason) >= 0 || /^[A-Za-z]+-missing$/.test(r.reason);
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #292 S4: the next / linked style write client, included ONLY in a modify_style body that sets one (after BRIDGE_WRITE_CLIENT_SRC,
 * whose gate it uses).
 *   __eoBridgeStyleNextLink(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['next-set' | 'link-set'], before: { value } } } with the
 *     applied entry matching args.field. A refusal the word /4 handler makes BEFORE its setter call (an explicit allowlist, incl.
 *     no-change) -> mutation NONE; set-threw / write-not-observed / an unknown reason -> uncertain, mutation UNKNOWN. A malformed
 *     receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_STYLE_NEXT_LINK_WRITE_CLIENT_SRC = `
  const __eoBridgeStyleNextLink = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,before'
        && Array.isArray(v.applied) && v.applied.join(',') === (args.field === 'next' ? 'next-set' : 'link-set') && v.before && typeof v.before === 'object';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'unsupported-field', 'document-unavailable', 'style-not-found', 'target-not-found', 'type-threw', 'type-mismatch', 'internal-missing', 'getter-threw', 'no-change', 'already-linked-elsewhere'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #507 U19: the next / link CLEAR client, included ONLY in a modify_style body that clears one (after
 * BRIDGE_WRITE_CLIENT_SRC, whose gate it uses). Args are {style, field} ONLY -- no target: the handler reads the
 * current value itself and (for 'link') resolves the partner by id via doc.GetAllStyles(), never a caller-supplied name.
 *   __eoBridgeStyleNextLinkClear(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['next-cleared' | 'link-cleared'], before: { value } } }
 *     with the applied entry matching args.field. A refusal the word /19 handler makes BEFORE its setter call (an explicit
 *     allowlist, incl. no-change and target-not-found -- the partner could not be resolved, nothing touched) -> mutation NONE;
 *     clear-threw / clear-not-observed / an unknown reason -> uncertain, mutation UNKNOWN. A malformed receipt ->
 *     UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_STYLE_NEXT_LINK_CLEAR_WRITE_CLIENT_SRC = `
  const __eoBridgeStyleNextLinkClear = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,before'
        && Array.isArray(v.applied) && v.applied.join(',') === (args.field === 'next' ? 'next-cleared' : 'link-cleared') && v.before && typeof v.before === 'object';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'unsupported-field', 'document-unavailable', 'style-not-found', 'internal-missing', 'getter-threw', 'no-change', 'target-not-found', 'already-linked-elsewhere'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #378 U2b-2: the hyperlink-remove write client, included ONLY in a remove_link body (after BRIDGE_WRITE_CLIENT_SRC,
 * whose gate it uses).
 *   __eoBridgeHyperlinkRemove(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. docx.hyperlink.remove.write/v1 has its own receipt: success is exactly { ok: true, value:
 *     { applied: ['link-removed'] } } -- no `before` field (unlike STYLE_NEXT_LINK_WRITE/NUMBERING_REMOVE_WRITE
 *     above: there is nothing about the removed link worth echoing back, the caller already sent its identity).
 *     A refusal the handler makes BEFORE its RemoveHyperlink() call (an explicit allowlist of its own pre-call
 *     reasons, incl. docx-link-field-code-unsupported -- a recognised HYPERLINK field, not a public-API-removable
 *     hyperlink) -> mutation NONE; remove-threw / write-not-observed / an unknown reason -> uncertain, mutation
 *     UNKNOWN (fail-closed: the unwrap may have partially happened). A malformed receipt -> UNEXPECTED_SHAPE
 *     (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_HYPERLINK_REMOVE_WRITE_CLIENT_SRC = `
  const __eoBridgeHyperlinkRemove = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === 'link-removed';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'internal-missing', 'target-ambiguous', 'target-not-found', 'docx-link-field-code-unsupported'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #470 (Track Changes 3/10): the revision-single-write
 * client, included ONLY in an accept_change/reject_change body (after BRIDGE_WRITE_CLIENT_SRC,
 * whose gate it uses).
 *   __eoBridgeRevisionSingleWrite(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. docx.revision.single.write/v1 has its own receipt: success is exactly
 *     { ok: true, value: { applied: ['accept-revision-change'] } } or
 *     { ok: true, value: { applied: ['reject-revision-change'] } } depending on args.action --
 *     the SAME "requested keys echoed back" convention, specialised to the one fixed string this
 *     capability ever produces for a given action (never both; never a different action's string).
 *     A refusal the handler makes BEFORE its Accept/RejectRevisionChange() call (an explicit
 *     allowlist of its own pre-call reasons) -> mutation NONE; accept-threw / reject-threw /
 *     write-not-observed / an unknown reason -> uncertain, mutation UNKNOWN (fail-closed: the
 *     accept/reject may have partially happened). A malformed receipt -> UNEXPECTED_SHAPE
 *     (uncertain). Never retried; the caller re-reads.
 *     GH #470 v8 fix (a LIVE finding on a disposable rev8-candidate test instance): on
 *     target-not-found/target-ambiguous this now ALSO forwards the Bridge's own per-field
 *     narrowing diagnostic (`counts`/`count`) -- the raw handler already computed and returned
 *     it, but this wrapper was dropping every key except ok/reason/uncertain/mutation, so the
 *     LIVE receipt never carried it. Both are validated defensively (plain numbers under the
 *     five known keys, or a plain integer) before being forwarded -- never anything else from
 *     the raw response, and never a value that is not a number.
 */
const BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC = `
  const __eoBridgeRevisionSingleWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    const wantApplied = args && args.action === 'accept' ? 'accept-revision-change' : 'reject-revision-change';
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === wantApplied;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'document-unavailable', 'internal-missing', 'target-ambiguous', 'target-not-found'];
    const pre = PRE.indexOf(r.reason) >= 0;
    const base = { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
    if (r.reason === 'target-not-found' && r.counts && typeof r.counts === 'object') {
      const KNOWN = ['author', 'type', 'value', 'date', 'reviewedElement'];
      const safe = {};
      for (const k of KNOWN) { if (typeof r.counts[k] === 'number') safe[k] = r.counts[k]; }
      if (Object.keys(r.counts).every(k => KNOWN.indexOf(k) >= 0) && Object.keys(safe).length === Object.keys(r.counts).length) base.counts = safe;
    }
    if (r.reason === 'target-ambiguous' && typeof r.count === 'number') base.count = r.count;
    return base;
  };
`;

/**
 * GH #485 U3 Unit C: the group-shape child image RESIZE write client, included ONLY in a
 * set_image_size body whose selector carries groupChildIndex (after BRIDGE_WRITE_CLIENT_SRC,
 * whose gate it uses).
 *   __eoBridgeGroupChildImageResize(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. docx.groupChild.image.resize.write/v1 has its own receipt: success is
 *     exactly { ok: true, value: { applied: ['group-child-resized'] } } -- no `before` field
 *     (the caller already has the before-size from its own fresh groupShapeImages read, the SAME
 *     fresh-observation contract every other image intent already follows). A refusal the
 *     handler makes BEFORE its setExtX/setExtY call (an explicit allowlist of its own pre-call
 *     reasons) -> mutation NONE; write-threw / write-not-observed / an unknown reason ->
 *     uncertain, mutation UNKNOWN (fail-closed: the resize may have partially happened --
 *     e.g. setExtX succeeded, setExtY threw). A malformed receipt -> UNEXPECTED_SHAPE (uncertain).
 *     Never retried; the caller re-reads.
 */
const BRIDGE_GROUP_CHILD_IMAGE_RESIZE_WRITE_CLIENT_SRC = `
  const __eoBridgeGroupChildImageResize = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === 'group-child-resized';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'document-unavailable', 'target-ambiguous', 'target-not-found', 'group-not-found', 'group-child-index-out-of-range', 'group-child-not-reachable'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #485 U3 Unit C follow-up: the group-shape child image REPLACE write client, included ONLY in
 * a replace_image body whose selector carries groupChildIndex (after BRIDGE_WRITE_CLIENT_SRC,
 * whose gate it uses -- the SAME shape BRIDGE_GROUP_CHILD_IMAGE_RESIZE_WRITE_CLIENT_SRC above
 * uses for resize, duplicated rather than shared per this family's own one-small-self-contained-
 * copy-per-capability convention).
 *   __eoBridgeGroupChildImageReplace(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. docx.groupChild.image.replace.write/v1 has its own receipt: success is
 *     exactly { ok: true, value: { applied: ['group-child-replaced'] } } -- no `before` field,
 *     the SAME fresh-observation contract the resize capability already follows. A refusal the
 *     handler makes BEFORE its setRasterImageId call (an explicit allowlist of its own pre-call
 *     reasons, including source-unresolvable -- Api.CreateImage never produced a usable id, so
 *     nothing was ever written) -> mutation NONE; write-threw / write-not-observed / an unknown
 *     reason -> uncertain, mutation UNKNOWN (fail-closed: setRasterImageId may have partially
 *     taken effect in a way the post-write re-check could not confirm). A malformed receipt ->
 *     UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_GROUP_CHILD_IMAGE_REPLACE_WRITE_CLIENT_SRC = `
  const __eoBridgeGroupChildImageReplace = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === 'group-child-replaced';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'document-unavailable', 'target-ambiguous', 'target-not-found', 'group-not-found', 'group-child-index-out-of-range', 'group-child-not-reachable', 'source-unresolvable'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #479 U11.2c-B: the tracked hyperlink removal write client, included ONLY in a remove_link body under track mode ON (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses -- the SAME shape the group-child
 * clients above use, duplicated per this file's one-small-self-contained-copy-per-capability convention).
 *   __eoBridgeHyperlinkRemoveTracked(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['link-removed-tracked'] } }. A refusal the handler makes BEFORE its first engine write (an explicit allowlist of its own
 *     pre-write reasons) -> mutation NONE; added-run-missing (AFTER the plain text run was added), write-threw, write-not-observed or an unknown reason -> uncertain, mutation UNKNOWN (fail-closed).
 *     A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_HYPERLINK_REMOVE_TRACKED_WRITE_CLIENT_SRC = `
  const __eoBridgeHyperlinkRemoveTracked = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === 'link-removed-tracked';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'document-unavailable', 'target-not-found', 'target-ambiguous', 'track-mode-off', 'internal-missing', 'tracked-remove-unsupported-target', 'tracked-remove-link-not-last'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #479 U11.2c-A: the tracked hyperlink ADD write client, included ONLY in an add_link body under track mode ON (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses -- the SAME shape as the remove client above).
 *   __eoBridgeHyperlinkAddTracked(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['link-added-tracked'] } }. A refusal the handler makes BEFORE its first engine write (an explicit allowlist of its own pre-write
 *     reasons) -> mutation NONE; add-hyperlink-null / write-threw / an unknown reason -> uncertain, mutation UNKNOWN (the tracked deletion may already have happened: fail-closed). A malformed receipt ->
 *     UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_HYPERLINK_ADD_TRACKED_WRITE_CLIENT_SRC = `
  const __eoBridgeHyperlinkAddTracked = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === 'link-added-tracked';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'document-unavailable', 'target-not-found', 'target-ambiguous', 'track-mode-off', 'internal-missing', 'selection-mismatch'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #481 U2: the footnote/endnote numbering write client, included ONLY in a set_note_numbering
 * body (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses -- the SAME shape the group-child clients
 * above use).
 *   __eoBridgeNotesNumberingWrite(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['note-numbering-section-set'] |
 *     ['note-numbering-document-set'], fields: [...the requested field names, any order] } }, with
 *     `fields` compared as a SET (sorted) against Object.keys(args.fields) -- never just counted, so a
 *     handler that silently dropped or swapped a field name is still caught. A refusal the handler
 *     makes BEFORE its first engine write (an explicit allowlist of its own pre-write reasons) ->
 *     mutation NONE; a readback mismatch AFTER the write, write-threw, or an unknown reason ->
 *     uncertain, mutation UNKNOWN (fail-closed: some fields may already have been written). A
 *     malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads (via
 *     read_note_numbering, GH #430 -- the generic M3 pipeline has no live read for this field at all,
 *     GH #412, so this receipt is the ONLY in-session signal; it is capped at DISPATCH_ONLY authority
 *     and never promoted to a live-verified claim, src/core/verification/orchestrate.cjs).
 */
const BRIDGE_NOTES_NUMBERING_WRITE_CLIENT_SRC = `
  const __eoBridgeNotesNumberingWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const wantApplied = args.scope === 'section' ? 'note-numbering-section-set' : 'note-numbering-document-set';
      const wantFields = Object.keys(args.fields || {}).slice().sort().join(',');
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,fields'
        && Array.isArray(v.applied) && v.applied.join(',') === wantApplied
        && Array.isArray(v.fields) && v.fields.slice().sort().join(',') === wantFields;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'section-index-out-of-range', 'internal-missing', 'unsupported-numfmt-value', 'unsupported-numrestart-value'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #488 U2 (parent #370/#426): the image docPr alt/title write client, included ONLY in a
 * set_image_alt_text body (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeImageAltTitleWrite(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain?, mutation }
 *     ONE write() call. args is FLAT: { image, alt?, title? } (never a nested `fields` object --
 *     this capability has no scope/kind axis alongside the written fields, unlike note-numbering).
 *     Success is exactly { ok: true, value: { applied: [...'image-docpr-alt-set'|'image-docpr-
 *     title-set', in that fixed order], alt: <the requested alt, or null if not requested>, title:
 *     <the requested title, or null> } } -- `applied` compared as the EXACT expected sequence
 *     (never just counted, so a handler that silently dropped one field is still caught), and
 *     `alt`/`title` compared against what was actually REQUESTED, never just checked for presence
 *     (so a handler that echoed the WRONG value back is caught here, before any save/reopen round).
 *     A refusal BEFORE any engine write (bad-args, document-unavailable, image-not-found, docpr-
 *     chain-not-found, internal-missing) -> mutation NONE; write-threw or readback-mismatch (AFTER
 *     an attempted write -- possibly partial, e.g. alt landed but title's own setter then threw) or
 *     an unknown reason -> uncertain, mutation UNKNOWN (fail-closed). A malformed receipt ->
 *     UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads (read_images, already
 *     public -- GH #488's own family module reuses that existing field, no new Bridge READ).
 */
const BRIDGE_IMAGE_ALTTITLE_WRITE_CLIENT_SRC = `
  const __eoBridgeImageAltTitleWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const wantApplied = [];
      if (args.alt !== undefined) wantApplied.push('image-docpr-alt-set');
      if (args.title !== undefined) wantApplied.push('image-docpr-title-set');
      const wantAlt = args.alt !== undefined ? args.alt : null;
      const wantTitle = args.title !== undefined ? args.title : null;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'alt,applied,title'
        && Array.isArray(v.applied) && v.applied.join(',') === wantApplied.join(',')
        && v.alt === wantAlt && v.title === wantTitle;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'image-not-found', 'docpr-chain-not-found', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #450 U2 (a): the table row exact-height write client -- the SAME fail-closed shape
 * BRIDGE_IMAGE_ALTTITLE_WRITE_CLIENT_SRC uses. The handler's own success shape is
 * { ok: true, value: { applied: ['table-row-exact-height-set'], heightTwips } }; PRE-dispatch-
 * safe refusals (never attempted a write) are bad-args/document-unavailable/table-not-found/
 * row-not-found/internal-missing (mutation NONE); write-threw/readback-mismatch happen AFTER the
 * internal setter already ran, so the caller cannot tell whether the write partially landed
 * (mutation UNKNOWN) -- the SAME "the write already happened" uncertainty the readback-mismatch
 * branch always carries.
 */
const BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC = `
  const __eoBridgeTableExactHeightWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,heightTwips'
        && Array.isArray(v.applied) && v.applied.join(',') === 'table-row-exact-height-set' && v.heightTwips === args.heightTwips;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'table-not-found', 'row-not-found', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #450 U2 (b): the table grid-sync write client -- the SAME fail-closed shape
 * BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC uses. The handler's own success shape is
 * { ok: true, value: { applied: ['table-grid-synced'], columnWidthsTwips } }; PRE-dispatch-
 * safe refusals (never attempted a write) are bad-args/document-unavailable/table-not-found/
 * column-count-mismatch/internal-missing (mutation NONE); write-threw/readback-mismatch happen
 * AFTER the internal setter already ran, so the caller cannot tell whether the write partially
 * landed (mutation UNKNOWN) -- the SAME "the write already happened" uncertainty the
 * readback-mismatch branch always carries.
 */
const BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC = `
  const __eoBridgeTableGridSyncWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,columnWidthsTwips'
        && Array.isArray(v.applied) && v.applied.join(',') === 'table-grid-synced' && Array.isArray(v.columnWidthsTwips) && v.columnWidthsTwips.join(',') === args.columnWidthsTwips.join(',');
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'table-not-found', 'column-count-mismatch', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #453 U2: the chart series marker SYMBOL+SIZE write client -- the SAME fail-closed shape
 * BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC uses. The handler's own success shape is
 * { ok: true, value: { applied, symbolName, symbolEnum, sizePt } }, where `applied` lists
 * 'chart-series-marker-symbol-set' and/or 'chart-series-marker-size-set' in that order, and the
 * fields NOT requested come back null. PRE-dispatch-safe refusals (never attempted a write) are
 * bad-args/document-unavailable/chart-not-found/series-not-found/marker-not-found/
 * unsupported-symbol-name/internal-missing (mutation NONE); write-threw/readback-mismatch happen
 * AFTER the internal setter already ran (mutation UNKNOWN), the SAME uncertainty every other
 * Bridge write client here already carries.
 */
const BRIDGE_CHART_SERIES_MARKER_WRITE_CLIENT_SRC = `
  const __eoBridgeChartSeriesMarkerWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const hasSymbol = args.symbolName !== undefined;
      const hasSize = args.sizePt !== undefined;
      const wantApplied = [];
      if (hasSymbol) wantApplied.push('chart-series-marker-symbol-set');
      if (hasSize) wantApplied.push('chart-series-marker-size-set');
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,sizePt,symbolEnum,symbolName'
        && Array.isArray(v.applied) && v.applied.join(',') === wantApplied.join(',')
        && v.symbolName === (hasSymbol ? args.symbolName : null) && v.sizePt === (hasSize ? args.sizePt : null);
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'chart-not-found', 'series-not-found', 'marker-not-found', 'unsupported-symbol-name', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #443 U2: the shape line headEnd/tailEnd write client, included ONLY in a set_shape_line body
 * that writes headEnd and/or tailEnd (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses -- the SAME
 * shape the chart-marker client above uses).
 *   __eoBridgeLineEndsWrite(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. docx.shape.lineEnds.write/v1 has its own receipt: success is
 *     { ok: true, value: { applied: [...] } } with `applied` naming exactly the requested end(s)
 *     ('line-head-end-set' / 'line-tail-end-set', in that order) -- the SAME "applied echoes the
 *     requested keys" discipline every generic Bridge write already uses, specialised here (like
 *     the chart-marker client above) because the set is request-shaped, not fixed. A refusal the
 *     handler makes BEFORE its setLn call (bad-args / document-unavailable / target-not-found /
 *     internal-missing) -> mutation NONE; write-threw or an unknown reason -> uncertain, mutation
 *     UNKNOWN (fail-closed: setHeadEnd may have taken effect before setTailEnd or spPr.setLn
 *     threw). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_LINE_ENDS_WRITE_CLIENT_SRC = `
  const __eoBridgeLineEndsWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const hasHead = args.headEnd !== undefined;
      const hasTail = args.tailEnd !== undefined;
      const wantApplied = [];
      if (hasHead) wantApplied.push('line-head-end-set');
      if (hasTail) wantApplied.push('line-tail-end-set');
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).join(',') === 'applied'
        && Array.isArray(v.applied) && v.applied.join(',') === wantApplied.join(',');
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'target-not-found', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #453 "B": the line chart group marker switch write client, included ONLY in a format_chart
 * body that writes `markers.show` on a line chart (after BRIDGE_WRITE_CLIENT_SRC, whose gate it
 * uses -- the SAME shape the chart-marker / line-ends clients above use).
 *   __eoBridgeLineChartShowMarkerWrite(bridge, capabilityId, args) -> { ok: true } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. docx.chart.lineChart.showMarker.write/v1 has its own receipt: success is
 *     { ok: true, value: { applied: ['chart-line-group-marker-set'], show } } with `show` echoing
 *     the requested boolean -- the SAME "applied echoes the requested keys" discipline every
 *     generic Bridge write already uses. A refusal the handler makes BEFORE its setMarker call
 *     (bad-args / document-unavailable / chart-not-found / not-a-line-chart / internal-missing) ->
 *     mutation NONE; write-threw or readback-mismatch happen AFTER the internal setter already
 *     ran (mutation UNKNOWN), the SAME uncertainty every other Bridge write client here already
 *     carries. A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_LINECHART_SHOWMARKER_WRITE_CLIENT_SRC = `
  const __eoBridgeLineChartShowMarkerWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,show'
        && Array.isArray(v.applied) && v.applied.join(',') === 'chart-line-group-marker-set' && v.show === args.show;
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'chart-not-found', 'not-a-line-chart', 'internal-missing', 'history-point-unavailable', 'history-point-threw'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #466 U1-G8: the table row cantSplit write client -- the SAME fail-closed shape BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC uses. Success is { ok: true, value: { table, row, requested, inSessionBefore, inSessionAfter,
 * applied: <the engine setter's name> | null, alreadySet } } with every echoed field matching the request (inSessionAfter === requested: the handler re-reads a FRESH row). A refusal made BEFORE any write (bad-args / document-unavailable /
 * table-not-found / row-not-found / internal-missing) -> mutation NONE; write-threw or readback-mismatch happen AFTER the setter ran (mutation UNKNOWN). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried.
 */
const BRIDGE_TABLE_ROW_CANTSPLIT_WRITE_CLIENT_SRC = `
  const __eoBridgeTableRowCantSplitWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'alreadySet,applied,inSessionAfter,inSessionBefore,requested,row,table'
        && v.table === args.table && v.row === args.row && v.requested === args.cantSplit && v.inSessionAfter === args.cantSplit && typeof v.inSessionBefore === 'boolean'
        && typeof v.alreadySet === 'boolean' && (v.alreadySet ? v.applied === null : (typeof v.applied === 'string' && v.applied !== ''));
      return shaped ? { ok: true, alreadySet: v.alreadySet === true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'table-not-found', 'row-not-found', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #466 U1-G12: the section columns clearStale write client -- the SAME fail-closed shape BRIDGE_TABLE_ROW_CANTSPLIT_WRITE_CLIENT_SRC uses. Success is { ok: true, value: { section, childrenBefore, childrenAfter, applied, alreadyClear } }:
 * a write has childrenAfter 0 and applied = the engine setter's name (a non-empty string); an idempotent no-op has childrenBefore 0, applied null and alreadyClear true (nothing written). A refusal made BEFORE any write (bad-args / document-unavailable /
 * section-not-found / internal-missing / columns-not-equal) -> mutation NONE; write-threw or readback-mismatch happen AFTER the setter ran (mutation UNKNOWN). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried.
 */
const BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC = `
  const __eoBridgeSectionColumnsClearStaleWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'alreadyClear,applied,childrenAfter,childrenBefore,section'
        && v.section === args.section && Number.isInteger(v.childrenBefore) && v.childrenBefore >= 0 && v.childrenAfter === 0 && typeof v.alreadyClear === 'boolean'
        && (v.alreadyClear ? (v.childrenBefore === 0 && v.applied === null) : (v.childrenBefore > 0 && typeof v.applied === 'string' && v.applied !== ''));
      return shaped ? { ok: true, alreadyClear: v.alreadyClear === true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'section-not-found', 'internal-missing', 'columns-not-equal'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #424 WRITE: the section page-numbering FORMAT / continue-from-previous write client, the
 * SAME fail-closed shape BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC uses. Success is
 * { ok: true, value: { applied, section } }: `applied` is a NAMED-step array ('pagenum-format-set'
 * and/or 'pagenum-continue-cleared', in that order, never both missing -- the capability itself
 * requires at least one field). A refusal made BEFORE any write (bad-args / document-unavailable /
 * section-not-found / unsupported-format / internal-missing) -> mutation NONE; write-threw happens
 * AFTER a setter call attempt (mutation UNKNOWN). A malformed receipt -> UNEXPECTED_SHAPE
 * (uncertain). Never retried.
 */
const BRIDGE_PAGENUMBERING_WRITE_CLIENT_SRC = `
  const __eoBridgePageNumberingWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,section'
        && v.section === args.section && Array.isArray(v.applied) && v.applied.length >= 1 && v.applied.every(x => x === 'pagenum-format-set' || x === 'pagenum-continue-cleared');
      return shaped ? { ok: true, applied: v.applied } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'section-not-found', 'unsupported-format', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #441 U-AF2: the textbox autofit write client.
 *   __eoBridgeTextboxAutofitWrite(bridge, capabilityId, args) -> { ok: true, applied, autofit } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['textbox-autofit-set'], autofit: <the requested name, echoed> } }.
 *     A refusal the handler makes BEFORE its setTextFitType call (bad-args / document-unavailable /
 *     drawing-not-found-live / not-a-textbox / internal-missing -- the AscFormat enum name
 *     unresolved) -> mutation NONE; write-threw or readback-mismatch (the setter was CALLED, so
 *     the write may have partially landed) -> uncertain, mutation UNKNOWN. A malformed receipt ->
 *     UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads (the stored package is the
 *     measure, the SAME deferred-field discipline every other no-live-read field in this file
 *     already uses -- fontScale/lnSpcReduction, the engine's own computed sub-fields of
 *     shrinkText, are RECORDED by the caller's stored readback, never JUDGED by this client).
 */
const BRIDGE_TEXTBOX_AUTOFIT_WRITE_CLIENT_SRC = `
  const __eoBridgeTextboxAutofitWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,autofit'
        && Array.isArray(v.applied) && v.applied.join(',') === 'textbox-autofit-set' && v.autofit === args.autofit;
      return shaped ? { ok: true, applied: v.applied, autofit: v.autofit } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'drawing-not-found-live', 'not-a-textbox', 'internal-missing'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #293 L7: the list detach write client, included ONLY in a set_numbering body with scope 'list' on a shared definition (after
 * BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeListDetach(bridge, capabilityId, args) -> { ok: true, moved } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied: ['list-detached'], before: { numId }, moved } } with moved equal to
 *     the number of members the caller sent. A refusal the word /5 handler makes BEFORE its CNum.Copy() call (an explicit allowlist, incl.
 *     nothing-to-detach and not-isolatable) -> mutation NONE; copy-threw / set-threw / write-not-observed / an unknown reason -> uncertain,
 *     mutation UNKNOWN. A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_LIST_DETACH_WRITE_CLIENT_SRC = `
  const __eoBridgeListDetach = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,before,moved'
        && Array.isArray(v.applied) && v.applied.join(',') === 'list-detached' && v.before && typeof v.before === 'object' && v.moved === args.members.length;
      return shaped ? { ok: true, moved: v.moved } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'invalid-level', 'document-unavailable', 'search-threw', 'target-not-found', 'target-ambiguous',
      'paragraph-unreadable', 'getNumbering-threw', 'level-mismatch', 'internal-missing', 'numpr-unreadable', 'abstract-unreadable', 'nums-threw',
      'nums-unreadable', 'paragraphs-unreadable', 'override-unreadable', 'member-unreadable', 'own-num-not-listed', 'not-numbered', 'members-mismatch',
      'others-mismatch', 'nothing-to-detach', 'order-unreadable', 'not-isolatable'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #332-#335: the table-property write client, included ONLY in a table-props body (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeTableWrite(bridge, capabilityId, args) -> { ok: true, table, observed } | { ok: false, reason, uncertain, mutation, ... }
 *     ONE write() call. sheet.table.write/v1 has its own receipt: success is exactly { ok: true, value: { applied: [property], table,
 *     observed } } with applied === [args.property], a string table and a string-or-boolean observed. A refusal the /19 handler makes
 *     BEFORE its editor call (an explicit allowlist of its pre-call reasons, incl. already-at-value -- no call was made) -> mutation
 *     NONE; ANY other reason (<call>-threw / <call>-error / no-effect / table-count-changed / other-table-changed /
 *     target-collateral-change / <property>-unexpected / tables-read-failed, or an unknown one) -> uncertain, mutation UNKNOWN: the
 *     table may have changed (fail-closed). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_TABLE_WRITE_CLIENT_SRC = `
  const __eoBridgeTableWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && Object.keys(v).sort().join(',') === 'applied,observed,table'
        && Array.isArray(v.applied) && v.applied.join(',') === args.property && typeof v.table === 'string' && (typeof v.observed === 'string' || typeof v.observed === 'boolean');
      return shaped ? { ok: true, table: v.table, observed: v.observed } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'unsupported-property', 'style-unknown', 'flag-unknown', 'value-not-boolean', 'totals-off-not-measured', 'name-invalid', 'ref-unparsable',
      'editor-missing', 'edit-not-allowed', 'workbook-locked', 'workbook-protected', 'sheet-not-found', 'sheet-ambiguous', 'table-not-found', 'table-ambiguous',
      'already-at-value', 'table-style-info-missing', 'header-row-missing', 'name-taken', 'range-unreadable', 'ref-moves-origin', 'ref-too-small', 'ref-overlaps',
      'c_oAscChangeFilterOptions-missing', 'c_oAscChangeTableStyleInfo-missing'];
    const pre = PRE.indexOf(r.reason) >= 0 || /^(asc_changeAutoFilter|asc_changeFormatTableInfo|asc_changeDisplayNameTable|asc_changeTableRange|asc_getWorksheetsCount|asc_getWorksheetName|asc_showWorksheet|asc_isProtectedWorkbook|asc_registerCallback|asc_unregisterCallback|canEdit)-missing$/.test(r.reason);
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN', observed: r.observed === undefined ? null : r.observed, errors: r.errors || null };
  };
`;

/**
 * GH #338-#342: the protection write client, included ONLY in a protection body (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 *   __eoBridgeProtectionWrite(bridge, capabilityId, args, requested) -> { ok: true, satisfied } | { ok: false, reason, uncertain, mutation }
 *     ONE write() call. Success is exactly { ok: true, value: { applied } } with applied === requested, or { ok: true, value: { applied: [],
 *     satisfied: true } } (the target state was already held -- no history). A refusal the /22 handlers make BEFORE their setter (an
 *     explicit allowlist) -> mutation NONE; setter-threw / no-effect / cells-walk-threw / any unknown reason -> uncertain, mutation
 *     UNKNOWN (fail-closed). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads.
 */
const BRIDGE_PROTECTION_WRITE_CLIENT_SRC = `
  const __eoBridgeProtectionWrite = (bridge, capabilityId, args, requested) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      if (Object.keys(r).sort().join(',') !== 'ok,value' || !v || typeof v !== 'object' || !Array.isArray(v.applied)) return odd;
      const keys = Object.keys(v).sort().join(',');
      if (keys === 'applied' && v.applied.join(',') === requested.join(',')) return { ok: true, satisfied: false };
      if (keys === 'applied,satisfied' && v.applied.length === 0 && v.satisfied === true) return { ok: true, satisfied: true };
      return odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'forbids-not-canonical', 'sheet-not-found', 'model-missing', 'protection-api-missing', 'history-missing', 'history-off',
      'credential-protected', 'protection-unreadable', 'invalid-value', 'range-shape-not-supported', 'sheet-protected', 'range-invalid', 'range-over-cap:10000',
      'capability-not-advertised'];
    const pre = PRE.indexOf(r.reason) >= 0 || /^flag-not-boolean:[A-Za-z]+$/.test(r.reason);
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #338-#342 remainder (W3): the workbook-protection write client, included ONLY in a workbook-protection body
 * (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses). Same receipt-parsing contract as
 * BRIDGE_PROTECTION_WRITE_CLIENT_SRC above (success is { applied } === requested, or { applied: [], satisfied: true }),
 * but its OWN pre-dispatch reason list -- the handler's refusals are bad-args / model-missing /
 * protection-api-missing / credential-unobservable / history-missing / history-off (all BEFORE any history point
 * or setter call, mutation NONE); setter-threw / no-effect happen AFTER the setter ran (mutation UNKNOWN,
 * uncertain) -- see the rev24-candidate handler, handler-wb-protection-write-v24.txt.
 */
const BRIDGE_WORKBOOK_PROTECTION_WRITE_CLIENT_SRC = `
  const __eoBridgeWorkbookProtectionWrite = (bridge, capabilityId, args, requested) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      if (Object.keys(r).sort().join(',') !== 'ok,value' || !v || typeof v !== 'object' || !Array.isArray(v.applied)) return odd;
      const keys = Object.keys(v).sort().join(',');
      if (keys === 'applied' && v.applied.join(',') === requested.join(',')) return { ok: true, satisfied: false };
      if (keys === 'applied,satisfied' && v.applied.length === 0 && v.satisfied === true) return { ok: true, satisfied: true };
      return odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'model-missing', 'protection-api-missing', 'credential-unobservable', 'history-missing', 'history-off', 'capability-not-advertised'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #453 C U2: the chart value-axis scale write client (docx.chart.axisScale.write/v1), included ONLY in a format_chart body that writes axes.val.min / max / majorUnit / minorUnit (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 * Success is exactly { ok: true, value } with `value.applied` equal to the requested field names in the handler's fixed order and EVERY requested field echoed back equal to the request (the SAME "applied echoes the request" discipline every
 * generic Bridge write already uses). A refusal the handler makes BEFORE any setter (the PRE list) -> mutation NONE; write-threw / readback-mismatch happen AFTER a setter ran (mutation UNKNOWN). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads the SAVED package.
 */
const BRIDGE_CHART_AXISSCALE_WRITE_CLIENT_SRC = `
  const __eoBridgeChartAxisScaleWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const want = ['min', 'max', 'majorUnit', 'minorUnit'].filter(k => args[k] !== undefined);
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && !Array.isArray(v)
        && Object.keys(v).sort().join(',') === ['applied'].concat(want).sort().join(',')
        && Array.isArray(v.applied) && v.applied.join(',') === want.join(',') && want.every(k => v[k] === args[k]);
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'chart-not-found', 'not-a-bar-or-line-chart', 'internal-missing', 'value-axis-not-found', 'value-axis-ambiguous', 'min-not-below-max', 'history-point-unavailable', 'history-point-threw'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #453 C U2: the clustered-column gapWidth / overlap write client (docx.chart.barGap.write/v1), included ONLY in a format_chart body that writes bar.gapWidth / bar.overlap (after BRIDGE_WRITE_CLIENT_SRC).
 * Success is exactly { ok: true, value } with `value.applied` equal to the requested field names in the handler's fixed order and EVERY requested field echoed back equal to the request (the SAME "applied echoes the request" discipline every
 * generic Bridge write already uses). A refusal the handler makes BEFORE any setter (the PRE list) -> mutation NONE; write-threw / readback-mismatch happen AFTER a setter ran (mutation UNKNOWN). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads the SAVED package.
 */
const BRIDGE_CHART_BARGAP_WRITE_CLIENT_SRC = `
  const __eoBridgeChartBarGapWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const want = ['gapWidth', 'overlap'].filter(k => args[k] !== undefined);
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && !Array.isArray(v)
        && Object.keys(v).sort().join(',') === ['applied'].concat(want).sort().join(',')
        && Array.isArray(v.applied) && v.applied.join(',') === want.join(',') && want.every(k => v[k] === args[k]);
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'chart-not-found', 'not-a-bar-chart', 'internal-missing', 'history-point-unavailable', 'history-point-threw'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

/**
 * GH #453 D U2: the chart data write client (docx.chart.data.write/v1), included ONLY in a set_chart_data body (after BRIDGE_WRITE_CLIENT_SRC, whose gate it uses).
 * Success is exactly { ok: true, value: { applied, workbook } } with `applied` equal to the requested parts in the handler's fixed order (series ascending, "values:<i>" then "name:<i>", then "categories") and workbook === 'rebuilt-from-cache'
 * (the SAME "applied echoes the request" discipline every generic Bridge write already uses). A refusal the handler makes BEFORE any setter (the PRE list) -> mutation NONE; write-threw / workbook-build-failed / readback-mismatch happen AFTER a setter
 * ran (mutation UNKNOWN). A malformed receipt -> UNEXPECTED_SHAPE (uncertain). Never retried; the caller re-reads the SAVED package.
 */
const BRIDGE_CHART_DATA_WRITE_CLIENT_SRC = `
  const __eoBridgeChartDataWrite = (bridge, capabilityId, args) => {
    const odd = { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' };
    let r;
    try { r = bridge.write(capabilityId, args); } catch (err) { return { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' }; }
    if (!r || typeof r !== 'object' || typeof r.ok !== 'boolean') return odd;
    if (r.ok === true) {
      const v = r.value;
      const want = [];
      const series = Array.isArray(args.series) ? args.series.slice().sort((a, b) => a.index - b.index) : [];
      for (const s of series) { if (s.values !== undefined) want.push('values:' + s.index); if (s.name !== undefined) want.push('name:' + s.index); }
      if (args.categories !== undefined) want.push('categories');
      const shaped = Object.keys(r).sort().join(',') === 'ok,value' && v && typeof v === 'object' && !Array.isArray(v) && Object.keys(v).sort().join(',') === 'applied,workbook'
        && Array.isArray(v.applied) && v.applied.join(',') === want.join(',') && v.workbook === 'rebuilt-from-cache';
      return shaped ? { ok: true } : odd;
    }
    if (typeof r.reason !== 'string' || !r.reason) return odd;
    const PRE = ['bad-args', 'document-unavailable', 'chart-not-found', 'not-a-bar-or-line-chart', 'internal-missing', 'series-not-found', 'length-mismatch', 'categories-ambiguous', 'history-point-unavailable', 'history-point-threw'];
    const pre = PRE.indexOf(r.reason) >= 0;
    return { ok: false, reason: 'BRIDGE:' + r.reason, uncertain: !pre, mutation: pre ? 'NONE' : 'UNKNOWN' };
  };
`;

module.exports = { BRIDGE_MAJOR, BRIDGE_CAPABILITIES, BRIDGE_CLIENT_SRC, BRIDGE_HYDRATIONS, BRIDGE_HYDRATE_CLIENT_SRC, BRIDGE_WRITES, BRIDGE_WRITE_CLIENT_SRC, BRIDGE_SERIES_STYLE_WRITE_CLIENT_SRC, BRIDGE_COPY_WRITE_CLIENT_SRC, BRIDGE_CHART_DELETE_WRITE_CLIENT_SRC, BRIDGE_DATA_POINT_STYLE_WRITE_CLIENT_SRC, BRIDGE_TABLE_WRITE_CLIENT_SRC, BRIDGE_NUMBERING_REMOVE_WRITE_CLIENT_SRC, BRIDGE_STYLE_NEXT_LINK_WRITE_CLIENT_SRC, BRIDGE_STYLE_NEXT_LINK_CLEAR_WRITE_CLIENT_SRC, BRIDGE_LIST_DETACH_WRITE_CLIENT_SRC, BRIDGE_HYPERLINK_REMOVE_WRITE_CLIENT_SRC, BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC, BRIDGE_GROUP_CHILD_IMAGE_RESIZE_WRITE_CLIENT_SRC, BRIDGE_GROUP_CHILD_IMAGE_REPLACE_WRITE_CLIENT_SRC, BRIDGE_HYPERLINK_REMOVE_TRACKED_WRITE_CLIENT_SRC, BRIDGE_HYPERLINK_ADD_TRACKED_WRITE_CLIENT_SRC, BRIDGE_NOTES_NUMBERING_WRITE_CLIENT_SRC, BRIDGE_IMAGE_ALTTITLE_WRITE_CLIENT_SRC, BRIDGE_TABLE_EXACT_HEIGHT_WRITE_CLIENT_SRC, BRIDGE_TABLE_GRID_SYNC_WRITE_CLIENT_SRC, BRIDGE_CHART_SERIES_MARKER_WRITE_CLIENT_SRC, BRIDGE_LINE_ENDS_WRITE_CLIENT_SRC, BRIDGE_LINECHART_SHOWMARKER_WRITE_CLIENT_SRC, BRIDGE_TABLE_ROW_CANTSPLIT_WRITE_CLIENT_SRC, BRIDGE_SECTION_COLUMNS_CLEARSTALE_WRITE_CLIENT_SRC, BRIDGE_PAGENUMBERING_WRITE_CLIENT_SRC, BRIDGE_CHART_AXISSCALE_WRITE_CLIENT_SRC, BRIDGE_CHART_BARGAP_WRITE_CLIENT_SRC, BRIDGE_CHART_DATA_WRITE_CLIENT_SRC, BRIDGE_TEXTBOX_AUTOFIT_WRITE_CLIENT_SRC, BRIDGE_PROTECTION_WRITE_CLIENT_SRC, BRIDGE_WORKBOOK_PROTECTION_WRITE_CLIENT_SRC };
