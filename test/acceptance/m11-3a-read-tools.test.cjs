'use strict';

/**
 * M11.3a -- READ tools xlsx_read / docx_read: handlers + schemas, WITHHELD. OFFLINE acceptance (owner GO, owner channel
 * 2026-10-09, after the M11.2 closure).
 *
 * The REAL product handler (src/server/read-tools.cjs) runs end to end against the REAL drivers and adapters:
 *   MCP args -> schema -> the M11.2 broker configSource (fake broker, own token) -> the canonical driver open(READ) +
 *   readLive + close -> normalizeInventory -> projection.
 * The editor is fake: XLSX command bodies run against an in-memory Api that has GETTERS ONLY (a write call would throw
 * and fail the read; every missing API name the body touches is logged), DOCX answers the real property query.
 * Proven: the accepted reads return structured results with DOCUMENT_MUTATION=0 / HISTORY_MUTATION=0 / WRITE=0 /
 * SAVE_REQUIRED=NO; every refused request (unknown / PARTIAL / NOT_MEASURED / INTERNAL / WRITE intent, malformed
 * arguments, credential injection, requester spoof, wrong fileId type) stops PRE-DISPATCH -- no broker call, no driver;
 * the tools stayed WITHHELD in M11.3a (neither listed nor callable); M11.3b.2 released exactly these two (see below).
 */

const test = require('node:test');
const { after } = test;
const assert = require('node:assert/strict');
const { PassThrough } = require('node:stream');

const docx = require('../../src/drivers/eurooffice/docx-driver.cjs');
const xlsx = require('../../src/drivers/eurooffice/xlsx-driver.cjs');
const { OPERATIONS, STATUS, createReadTool, validateReadRequest, writeIntents, inputSchema } = require('../../src/server/read-tools.cjs');
const { buildServerTools } = require('../../src/server/server-tools.cjs');
const { createMcpServer } = require('../../src/server/mcp.cjs');
const { exposedTools, TOOL_ROWS } = require('../../src/server/tools.cjs');

const fs = require('node:fs');
const path = require('node:path');

const { PAGE, BROKER, TOKEN, FILE, fakeBroker, xlsxEditor, docxEditor, NON_MUTATION } = require('../fakes/read-editors.cjs');

// GH #429: a fake nc-webdav-broker-v2 'get' source -- NEVER the live property-query fake above.
// `bytes`: the exact package the fake broker answers with (a real fixture file, to prove the
// zip/XML extraction against REAL bytes, not a hand-built synthetic zip).
function fakeCorePropertiesSource(bytes) {
  const calls = [];
  return {
    calls,
    readPackage: async fileId => {
      calls.push(fileId);
      return { ok: true, bytes };
    },
  };
}

const drivers = [];
after(async () => { for (const d of drivers) await d.close().catch(() => null); });

/** The real read tool on the real driver; only the editor, the broker and the timings are fakes. */
function tool(format, ed, broker, corePropertiesSource = null) {
  const createDriver = (fmt, deps) => {
    assert.equal(deps.configSource.kind, 'BROKER', 'the handler hands the driver the broker configSource');
    const ctor = fmt === 'xlsx' ? xlsx.createEuroOfficeXlsxDriver : docx.createEuroOfficeDocxDriver;
    const d = ctor({ ...deps, pollMs: 5, closeAckTimeoutMs: 200, timeoutMs: 2000 });
    drivers.push(d);
    // the driver-API level proof: a READ never calls the write/save surface of the canonical driver
    for (const m of ['dispatch', 'forceSave']) { const real = d[m].bind(d); d[m] = (...a) => { ed.api[m] += 1; return real(...a); }; }
    return d;
  };
  // GH #429: corePropertiesSource is only wired for docx -- an extra arg xlsx_read's own createReadTool call never uses.
  return createReadTool(format, { configSource: broker.source, loadPlaywright: ed.loadPlaywright, createDriver, corePropertiesSource });
}

async function noDirectFetch(fn) {
  const real = globalThis.fetch;
  let direct = 0;
  globalThis.fetch = async () => { direct += 1; throw new Error('the product READ path must not fetch Nextcloud directly'); };
  try { const out = await fn(); assert.equal(direct, 0, 'no direct Nextcloud / Basic-auth fetch'); return out; } finally { globalThis.fetch = real; }
}

// ---- inventory ----------------------------------------------------------------------------------------------------

const accepted = f => Object.entries(OPERATIONS[f]).filter(([, o]) => o.status === STATUS.ACCEPTED).map(([k]) => k);
const byStatus = s => ['xlsx', 'docx'].flatMap(f => Object.entries(OPERATIONS[f]).filter(([, o]) => o.status === s).map(([k]) => `${f}:${k}`));

test('INVENTORY: the accepted READ allowlist, every catalogue row carries evidence, the 80 routed intents are WRITE', () => {
  // X-O05/4: read_charts PARTIAL -> ACCEPTED (effectiveLabels, per-point, via chart.dataLabels.effective.read/v1) --
  // conditional on this round's LIVE acceptance; revert this line too if that run does not PASS.
  // X-O08 (/14): read_drawings PARTIAL -> ACCEPTED too (parent/kind/name/pos/width/height/rotation/flip: M7 S2b;
  // shape fill/line via drawing.fillLineColor.read/v1, bridge /14; the X-O09 evidence this status carried alone is
  // a narrow, unrelated image-height preservation note, same precedent as read_pivots's own M7-H note).
  // L-08 unit 2: read_conditional_formats PARTIAL -> ACCEPTED (the write-schema mirror, LIVE l08-r1).
  // L-09 unit 1: read_layout (NEW, was not in the catalogue) -> ACCEPTED. L-10: read_freeze_panes (NEW) -> ACCEPTED; L-10b: read_page_setup / read_filter (NEW) -> ACCEPTED (LIVE on a pre-seeded fixture).
  // GH #137 U1: read_runs (NEW) -> ACCEPTED -- the product READ mirror of format_run (X-F04), released before that
  // family's own WRITE (test/acceptance/gh137-u1-read-runs-release.test.cjs).
  // GH #140 U2: read_pivots PARTIAL -> ACCEPTED -- a dedicated projection of inventory.cjs's already-
  // computed, content-proven pivot read (pivot-source.cjs withProvenPivots()), never a read_charts widening.
  // GH #133: read_sheet_state (sheet visibility + the active sheet) -> ACCEPTED, a field-select over the existing sheetVisibility / panes axes.
  // GH #224: read_styles (NEW, dedicated) -> ACCEPTED -- the style DEFINITIONS of the canonical inventory's document.styles; scope = the GetAllStyles enumeration.
  // GH #225: read_numbering PARTIAL -> ACCEPTED -- present/type/numId/level/levelFormats (Word Bridge,
  // B19 parity) + format fields (ToJSON, the SAME path numbering.cjs's own WRITE-side verification uses).
  // GH #268b: read_images PARTIAL -> ACCEPTED (the release flip, after the g268v1 SEED_OK): the page-side GetAllImages + ToJSON projection, no image bytes.
  // GH #269b: read_comments NOT_MEASURED -> ACCEPTED (g269bv2 LIVE PASS): the main document's comments, the range anchor a named gap.
  // GH #227: read_section_flags INTERNAL -> ACCEPTED -- titlePage/evenAndOdd through the SAME B21 Bridge
  // READ (docx.section.variantState.read/v1) the write-side header/footer family already runtime-gates.
  // GH #363 2nd unit: read_effective_fill (NEW) -> ACCEPTED -- the per-cell CF-EVALUATED fill, through the
  // DS Bridge candidate sheet.cells.compiledStyle.read/v1 (rev28-table-autofilter-criteria-candidate,
  // extended; NOT installed anywhere, degrades to CAPABILITY_MISSING); bounded to 200 cells.
  assert.deepEqual(accepted('xlsx'), ['workbook_overview', 'read_range', 'read_validations', 'read_charts', 'read_pivots', 'read_drawings', 'read_conditional_formats', 'read_effective_fill', 'read_layout', 'read_freeze_panes', 'read_sheet_state', 'read_page_setup', 'read_filter', 'read_comments', 'read_tables', 'read_hyperlinks', 'read_protection', 'read_print_area', 'read_defined_names', 'read_runs', 'read_array_formulas', 'read_print_rendering']);
  // GH #420 U2 round 3: read_content_controls PARTIAL -> ACCEPTED (the field shapes measured
  // LIVE, the dispatch wiring itself could not run pre-dispatch while PARTIAL -- checkOperation
  // refuses any non-ACCEPTED op before the driver is ever reached).
  assert.deepEqual(accepted('docx'), ['read_text', 'read_formatting', 'read_tables', 'read_headers_footers', 'read_page_setup', 'read_bookmarks', 'read_numbering', 'read_styles', 'read_notes', 'read_images', 'read_content_controls', 'read_comments', 'read_core_properties', 'read_note_numbering', 'read_section_flags', 'read_shapes', 'read_charts', 'read_tracked_changes']);
  assert.equal(byStatus(STATUS.PARTIAL).length, 1); // GH #268b release flip: PARTIAL 2 -> 1; L-08 + X-O08: 6 -> 4; GH #140 U2: 4 -> 3; GH #225: 3 -> 2; GH #226 3: read_notes 2 -> 1; GH #268b: read_images NOT_MEASURED -> PARTIAL 1 -> 2 (the release flip is a separate commit); GH #420 U2: read_content_controls (NEW) 1 -> 2; GH #420 U2 round 3: read_content_controls PARTIAL -> ACCEPTED, 2 -> 1
  assert.equal(byStatus(STATUS.NOT_MEASURED).length, 0); // GH #269b: read_comments 2 -> 1; GH #268b: 3 -> 2; GH #356/#357: read_print_rendering 1 -> 0
  assert.equal(byStatus(STATUS.INTERNAL).length, 0); // GH #227: 1 -> 0, the last INTERNAL docx op released
  for (const f of ['xlsx', 'docx']) for (const [k, o] of Object.entries(OPERATIONS[f])) assert.ok(o.evidence && o.evidence.length > 3, `${f}:${k} evidence`);
  // fa7244ac/3: set_autofilter_range / remove_autofilter join XLSX_CANDIDATES (write-tools.cjs/tools.cjs), 77 -> 79
  assert.equal(writeIntents().size, 80);
  for (const f of ['xlsx', 'docx']) for (const k of Object.keys(OPERATIONS[f])) assert.equal(writeIntents().has(k), false, `${k} is not a write intent`);
});

test('SCHEMA: fileId + operation required, only accepted operations offered, no credential or requester field, additionalProperties false', () => {
  for (const f of ['xlsx', 'docx']) {
    const s = inputSchema(f);
    assert.deepEqual(s.required, ['fileId', 'operation']);
    assert.equal(s.additionalProperties, false);
    assert.equal(s.properties.fileId.type, 'string');
    assert.deepEqual(s.properties.operation.enum, accepted(f));
    for (const k of Object.keys(s.properties)) assert.equal(/user|pass|secret|token|cred|vault|key|requester|uid|owner|actor/i.test(k), false, `${f}.${k}`);
  }
});

// ---- valid reads through the real stack -----------------------------------------------------------------------------

test('VALID_XLSX_READ: read_range + workbook_overview + read_validations + read_charts + read_drawings -- broker READ config, real driver/adapter, non-mutating', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('xlsx');
    const ed = xlsxEditor();
    const t = tool('xlsx', ed, b);
    const r = await t.handler({ fileId: FILE, operation: 'read_range', sheet: 'Budget', range: 'A1:B3' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.complete, true);
    assert.deepEqual(r.result.cells.map(c => [c.address, c.v]), [['A1', 'Item'], ['B1', 'Amount'], ['A2', 'Rent'], ['B2', '1200'], ['A3', 'Food'], ['B3', '340']]);
    // GitHub #72: each cell carries its value type; without format/style no other field appears
    assert.deepEqual(r.result.cells.map(c => [c.address, c.type]), [['A1', 'text'], ['B1', 'text'], ['A2', 'text'], ['B2', 'number'], ['A3', 'text'], ['B3', 'number']]);
    for (const c of r.result.cells) assert.deepEqual(Object.keys(c).sort(), ['address', 'f', 'merge', 'type', 'v']);
    assert.equal(b.calls.length, 1);
    assert.equal(b.calls[0].bearer, TOKEN, 'the own token only');
    assert.deepEqual(Object.keys(b.calls[0].body).sort(), ['fileId', 'instance', 'op', 'requestedMode']);
    assert.equal(b.calls[0].body.requestedMode, 'READ');
    assert.ok(ed.log.includes('read-body'), 'the canonical readLive query ran (core dispatch of the READ)');
    NON_MUTATION(ed, r);

    const o = await t.handler({ fileId: FILE, operation: 'workbook_overview' });
    assert.equal(o.ok, true, JSON.stringify(o));
    assert.deepEqual(o.result.sheets, [{ name: 'Budget', index: 0, used: 'A1:B3' }]);
    NON_MUTATION(ed, o);

    const v = await t.handler({ fileId: FILE, operation: 'read_validations', sheet: 'Budget', range: 'B2:B3' });
    assert.equal(v.ok, true, JSON.stringify(v));
    assert.deepEqual(v.result.validation, { type: 'xlValidateWholeNumber', alertStyle: 'xlValidAlertStop', operator: 'xlBetween', formula1: '0', formula2: '10000' });
    NON_MUTATION(ed, v);

    // L-22e GREEN: a type 'custom' rule with a RELATIVE formula on C2:C4 -- the fixture's GetFormula1()
    // answers '=A1>0' (the sheet's own active cell, A1, never C2) through the SAME real readQuery the
    // driver generates. read_validations must re-anchor it to the range's own first cell, matching what
    // was actually written, never returning the raw, active-cell-shifted text.
    const vc = await t.handler({ fileId: FILE, operation: 'read_validations', sheet: 'Budget', range: 'C2:C4' });
    assert.equal(vc.ok, true, JSON.stringify(vc));
    assert.deepEqual(vc.result.validation, { type: 'xlValidateCustom', alertStyle: 'xlValidAlertStop', operator: 'xlBetween', formula1: '=C2>0', formula2: '' });
    assert.ok(!('activeCell' in vc.result.validation), 'activeCell is an internal field, never part of this tool\'s own public contract');
    NON_MUTATION(ed, vc);

    // L-09 unit 1: read_layout through the REAL driver's layout read (GetEntireColumn / GetEntireRow on the fake editor): B 20.43 wide, C hidden, row 2 30 high, row 3 hidden.
    const lay = await t.handler({ fileId: FILE, operation: 'read_layout', sheet: 'Budget', range: 'B2:C3' });
    assert.equal(lay.ok, true, JSON.stringify(lay));
    assert.deepEqual(lay.result.columns.B, { width: 20.43, hidden: false });
    assert.equal(lay.result.columns.C.hidden, true);
    assert.equal(lay.result.columns.C.width, null);
    assert.match(lay.result.columns.C.reason, /^HIDDEN:/);
    assert.deepEqual(lay.result.rows[2], { height: 30, hidden: false });
    assert.equal(lay.result.rows[3].hidden, true);
    assert.equal(lay.result.rows[3].height, null);
    const layMissing = await t.handler({ fileId: FILE, operation: 'read_layout', sheet: 'NoSuchSheet', range: 'A1:B2' });
    assert.equal(layMissing.result.error, 'SHEET_NOT_FOUND', 'a non-existent sheet is named, never a guessed default layout');
    NON_MUTATION(ed, lay);

    // L-10: read_freeze_panes through the REAL driver. The freeze read goes through a DS Bridge capability that needs the editor's internal model, which the fake does not carry, so it surfaces
    // as a NAMED gap -- never "not frozen" (the LIVE acceptance is test/live/release-l10-sheet-settings-product.live.cjs, LIVE r1 green).
    const fp = await t.handler({ fileId: FILE, operation: 'read_freeze_panes', sheet: 'Budget' });
    assert.equal(fp.ok, true, JSON.stringify(fp));
    assert.equal(fp.result.frozen, null);
    assert.match(fp.result.reason, /^UNOBSERVABLE:BRIDGE:/);
    NON_MUTATION(ed, fp);
    const fpMissing = await t.handler({ fileId: FILE, operation: 'read_freeze_panes', sheet: 'NoSuchSheet' });
    assert.equal(fpMissing.result.error, 'SHEET_NOT_FOUND', 'a non-existent sheet is named');
    NON_MUTATION(ed, fpMissing);
    // L-10b: read_page_setup / read_filter through the REAL driver. The page getters answer on the fake (landscape, headings on, the public margins) and a sheet without an AutoFilter reads { range: null, filters: [] };
    // the print half goes through a DS Bridge capability the fake does not carry, so it surfaces as a NAMED gap and the two halves fail independently.
    const ps = await t.handler({ fileId: FILE, operation: 'read_page_setup', sheet: 'Budget' });
    assert.equal(ps.ok, true, JSON.stringify(ps));
    assert.deepEqual(ps.result.page, { orientation: 'landscape', printGridlines: PAGE.printGridlines, printHeadings: PAGE.printHeadings, topMargin: PAGE.topMargin, bottomMargin: PAGE.bottomMargin, leftMargin: PAGE.leftMargin, rightMargin: PAGE.rightMargin });
    assert.match(ps.result.print.reason, /^UNOBSERVABLE:BRIDGE:/, 'the two halves fail independently');
    NON_MUTATION(ed, ps);
    const fl = await t.handler({ fileId: FILE, operation: 'read_filter', sheet: 'Budget' });
    assert.equal(fl.ok, true, JSON.stringify(fl));
    assert.deepEqual(fl.result, { sheet: 'Budget', range: null, filters: [], engineShapes: [] });
    NON_MUTATION(ed, fl);
    // GH #134: read_print_area through the REAL driver -- the defined-names read is the DS Bridge workbook.definedNames.read/v1
    const pa = await t.handler({ fileId: FILE, operation: 'read_print_area', sheet: 'Budget' });
    assert.equal(pa.ok, true, JSON.stringify(pa));
    // the fake editor carries no internal model, so the names read is a NAMED gap -- never { set: false } (absence) on an unread reader
    assert.deepEqual(pa.result, { sheet: 'Budget', printArea: 'UNOBSERVABLE:BRIDGE:model-missing' });
    NON_MUTATION(ed, pa);
    // GH #134 P2: read_defined_names through the REAL driver -- the same defined-names read; on the fake editor a NAMED gap, never an empty list
    const dn = await t.handler({ fileId: FILE, operation: 'read_defined_names' });
    assert.equal(dn.ok, true, JSON.stringify(dn));
    assert.deepEqual(dn.result, { names: 'UNOBSERVABLE:BRIDGE:model-missing' });
    NON_MUTATION(ed, dn);
    for (const op of ['read_page_setup', 'read_filter', 'read_print_area']) {
      const miss = await t.handler({ fileId: FILE, operation: op, sheet: 'NoSuchSheet' });
      assert.equal(miss.result.error, 'SHEET_NOT_FOUND', `${op}: a non-existent sheet is named`);
    }

    // X-O05/4: effectiveLabels through the REAL chart.dataLabels.effective.read/v1 bridge-block (installBridge
    // runs the actual patch code, not an imitation) -- point 1 (Food, 340) carries the fixture's POINT override,
    // point 0 (Rent, 1200) falls through to SERIES, exactly the point->series->chart precedence the design covers.
    const ch = await t.handler({ fileId: FILE, operation: 'read_charts' });
    assert.equal(ch.ok, true, JSON.stringify(ch));
    assert.equal(ch.result.sheets.length, 1);
    const spend = ch.result.sheets[0].charts[0];
    assert.equal(spend.name, 'Spend');
    assert.deepEqual(spend.effectiveLabels['0:0'], { level: 'SERIES', showSerName: false, showCatName: false, showVal: false, showPercent: false });
    assert.deepEqual(spend.effectiveLabels['0:1'], { level: 'POINT', showSerName: true, showCatName: false, showVal: false, showPercent: false });
    NON_MUTATION(ed, ch);

    const chOne = await t.handler({ fileId: FILE, operation: 'read_charts', sheet: 'Budget' });
    assert.deepEqual(chOne.result.sheets.map(s => s.sheet), ['Budget'], 'an explicit sheet scopes the result to just that sheet');
    const chMissing = await t.handler({ fileId: FILE, operation: 'read_charts', sheet: 'NoSuchSheet' });
    assert.equal(chMissing.result.sheets[0].reason, 'UNOBSERVABLE:sheet-missing', 'a non-existent sheet names the gap, never a guessed empty list');
    NON_MUTATION(ed, chMissing);

    // X-O08 (/14): the SAME public-getter fields M7-S2b measured LIVE (parent/kind/name/pos/width/height/
    // rotation/flip, docs/evidence/M7-S2B-DRAWING-PROBE.md) + strokeWidth (X-O08-7, PUBLIC-readable) + the
    // bridge-backed fillLineColor.
    // DS9346 (owner D5=B, VALTAS, docs/DS9346-RUNTIME-RETIREMENT.md): the fixture bridge (ds-bridge-runtime.cjs)
    // now loads the 9.3.5.0 block, which carries the FULL capability set (including fillLineColor) -- so the
    // capability IS advertised here. The gap is now at the GETTER level, not the capability level: this fixture's
    // shape lacks the internal chain the handler needs, so each sub-field degrades to 'UNOBSERVABLE:internal-chain-broken'.
    const dr = await t.handler({ fileId: FILE, operation: 'read_drawings' });
    assert.equal(dr.ok, true, JSON.stringify(dr));
    assert.equal(dr.result.sheets.length, 1);
    const logo = dr.result.sheets[0].drawings[0];
    assert.equal(logo.kind, 'shape');
    assert.equal(logo.name, 'Logo');
    assert.equal(logo.parent, 'Budget');
    assert.deepEqual(logo.pos, { fromCol: 2, colOffset: 0, fromRow: 1, rowOffset: 0 });
    assert.deepEqual([logo.width, logo.height, logo.rotation, logo.flipH, logo.flipV], [914400, 457200, 0, false, false]);
    assert.equal(logo.strokeWidth, 19050, 'PUBLIC GetLine().GetWidth() -- X-O08-7');
    assert.deepEqual(logo.fillLineColor, { fill: 'UNOBSERVABLE:internal-chain-broken', line: 'UNOBSERVABLE:internal-chain-broken' }, 'DS9346: the capability is now present, the fixture\'s own getter chain is not, never a guessed colour');
    NON_MUTATION(ed, dr);

    const drOne = await t.handler({ fileId: FILE, operation: 'read_drawings', sheet: 'Budget' });
    assert.deepEqual(drOne.result.sheets.map(s => s.sheet), ['Budget'], 'an explicit sheet scopes the result to just that sheet');
    const drMissing = await t.handler({ fileId: FILE, operation: 'read_drawings', sheet: 'NoSuchSheet' });
    assert.equal(drMissing.result.sheets[0].reason, 'UNOBSERVABLE:sheet-missing', 'a non-existent sheet names the gap, never a guessed empty list');
    NON_MUTATION(ed, drMissing);

    assert.equal(ed.launches(), 21); // GH #134: +2 (read_print_area on Budget + on NoSuchSheet); P2: +1 (read_defined_names); L-22e: +1 (read_validations on C2:C4, the custom/relative re-anchor case)
  });
});

test('VALID_DOCX_READ: the sixteen accepted operations -- broker READ config, real driver/adapter, non-mutating, no PARTIAL/INTERNAL field', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const t = tool('docx', ed, b);
    const results = {};
    // GH #429/#430: read_core_properties and read_note_numbering are EXCLUDED from this generic
    // loop -- both read their fields from a package-level broker read (nc-webdav-broker-v2 'get'),
    // not this fixture's live property query at all, and both refuse outright without a configured
    // corePropertiesSource (by design, no live fallback). Their own dedicated tests, each with its
    // own fake package source, follow below.
    for (const op of accepted('docx').filter(o => o !== 'read_core_properties' && o !== 'read_note_numbering')) {
      const r = await t.handler({ fileId: FILE, operation: op });
      assert.equal(r.ok, true, `${op}: ${JSON.stringify(r)}`);
      assert.equal(r.complete, true);
      NON_MUTATION(ed, r);
      results[op] = r.result;
      // gridCalc (PARTIAL), the internal gate: never projected.
      // GH #225: 'numbering' is read_numbering's OWN accepted field now -- excluded from ITS OWN check,
      // still checked against every OTHER operation's result (a leak there would still be a defect).
      // GH #227: 'titlePage'/'evenAndOdd' is read_section_flags's OWN accepted field now -- same rule.
      const leak = new RegExp([op === 'read_numbering' ? null : 'numbering', 'removeNumPr', 'gridCalc', op === 'read_section_flags' ? null : 'titlePage', op === 'read_section_flags' ? null : 'evenAndOdd', 'internalGate'].filter(Boolean).join('|'));
      assert.equal(leak.test(JSON.stringify(r.result)), false, `${op} leaks a refused field`);
    }
    // GH #269b: read_comments -- the driver's rows projected with `solved` named `resolved`.
    // GH #484 U7: `anchor` is no longer unconditionally the bare gap -- this generic loop runs
    // with NO corePropertiesSource (line 271), so the stored-package override degrades to its own
    // named `stored-read-unavailable` gap (the SAME additive-never-refuses promise read_formatting's
    // noProofRead already makes: the read itself still succeeds, r.ok/r.complete above unaffected),
    // and `complete` here (this projection's OWN field, NOT the top-level r.complete) is now false
    // because `anchor` is no longer exempted from that check. The RESOLVED case, through a real
    // fixture package, has its own dedicated test below (read_comments' anchor, GH #484 U7).
    assert.deepEqual(results.read_comments, { comments: [{ id: 'c1', text: 'a note', author: 'Ann', userId: 'u1', timeUtc: 1792420516000, quote: 'Hello', resolved: false, replies: [{ text: 'a reply', author: 'Bob', userId: 'u2' }], anchor: 'UNOBSERVABLE:stored-read-unavailable:no broker package source configured' }], complete: false });
    // GH #429: read_core_properties has its OWN dedicated test below (excluded from this loop).
    assert.deepEqual(results.read_text.blocks.map(x => x.kind), ['heading', 'paragraph', 'list', 'table']);
    assert.equal(results.read_text.blocks[1].text, 'Hello world');
    assert.deepEqual(results.read_text.blocks[2].items, ['one', 'two']);
    assert.equal(results.read_formatting.units[1].text, 'Hello world');
    assert.deepEqual(results.read_formatting.units[1].format, { alignment: 'left' });
    assert.deepEqual(results.read_formatting.defaultText, { fontFamily: 'Arial', fontSize: 11 });
    assert.deepEqual(results.read_tables.tables[0].rows[0].map(c => c.text), ['a', 'b']);
    assert.equal(results.read_headers_footers.sections[0].header.default.paras[0].text, 'Head');
    // GH #223: the shared fixture seeds no page-setup fields at all -- every field reads the
    // driver's own UNOBSERVABLE:unread, never a guessed 0/default (the SAME discipline the W11
    // WRITE side's own inventory.cjs measured()/measuredArr() already enforces).
    assert.deepEqual(results.read_page_setup.sections, [{
      index: 0, pageWidth: 'UNOBSERVABLE:unread', pageHeight: 'UNOBSERVABLE:unread',
      margins: { top: 'UNOBSERVABLE:unread', right: 'UNOBSERVABLE:unread', bottom: 'UNOBSERVABLE:unread', left: 'UNOBSERVABLE:unread' },
      columnsCount: 'UNOBSERVABLE:unread', columnsSpaces: 'UNOBSERVABLE:unread', startPageNumber: 'UNOBSERVABLE:unread', type: 'UNOBSERVABLE:unread',
      // GH #464 U1c-b: the header / footer distances are a STORED-package read; this broker-less harness names the gap (never a guessed number)
      headerDistance: 'UNOBSERVABLE:section-distances-stored-read-unavailable: no broker package source configured', footerDistance: 'UNOBSERVABLE:section-distances-stored-read-unavailable: no broker package source configured',
      // GH #424 U1a: the stored pgNumType start / fmt, same named gap; the live startPageNumber is not -1 here
      pageNumberStart: 'UNOBSERVABLE:section-page-numbers-stored-read-unavailable: no broker package source configured', pageNumberFormat: 'UNOBSERVABLE:section-page-numbers-stored-read-unavailable: no broker package source configured', startPageNumberIsEngineSentinel: false,
    }]);
    assert.deepEqual(results.read_bookmarks.bookmarks, [{ name: 'bm1', text: 'Hello' }]);
    // GH #225: against THIS shared fixture (one paragraphs[] entry, text 'Hello world', attached to a
    // plain <p> -- not a <li>), the numbering it carries (level/numId, no `present` key) is INCONSISTENT
    // by the SAME rule families/list.cjs's own listState() already enforces (a non-list-item paragraph's
    // numbering must read present:false) -- fail-closed, not silently accepted. 'Budget'/'one'/'two' have
    // no matching paragraphs[] entry at all (hits.length!==1 in inventory.cjs's numberingOf) -> unread.
    // The POSITIVE (present:true, format fields, shared-numId) cases are test/acceptance/
    // gh225-docx-numbering-read.test.cjs's own purpose-built fixtures, not this shared one.
    assert.deepEqual(results.read_numbering.items, [
      { text: 'Budget', kind: 'heading', numbering: null, numberingGap: 'unread' },
      { text: 'Hello world', kind: 'paragraph', numbering: null, numberingGap: 'inconsistent' },
      { text: 'one', kind: 'list_item', numbering: null, numberingGap: 'unread' },
      { text: 'two', kind: 'list_item', numbering: null, numberingGap: 'unread' },
    ]);
    // GH #224: read_styles against THIS shared fixture (no document.styles in the canned property result) -> the map
    // was never read: a NAMED gap (styles:null), NEVER an empty list that would read as "the document has no styles".
    assert.equal(results.read_styles.styles, null);
    assert.match(results.read_styles.scope, /GetAllStyles/);
    // GH #227: against THIS shared fixture, the canned property result's own section already carries
    // titlePage:true/evenAndOdd:false (read-editors.cjs PROPERTY_RESULT.document.sections[0]) -- the
    // SAME values read_page_setup's and read_headers_footers' own section-0 objects are built from.
    assert.deepEqual(results.read_section_flags.sections, [{ index: 0, titlePage: true, evenAndOdd: false }]);
    // GH #226 3: against THIS shared fixture the canned property result carries no note chains -> both kinds NAMED unread (null) and the read NOT complete, never an empty list.
    assert.deepEqual(results.read_notes, { footnotes: null, endnotes: null, complete: false });
    // GH #379: against THIS shared fixture (no document.shapes/charts in the canned property result) -> both
    // read as a NAMED whole-axis gap (shapes/charts: null, gap:'UNOBSERVABLE:unread'), never an empty list.
    // GH #446 U2: the document-level `groups` is its own named gap (no broker package source on this fixture), independent of the live shape list
    assert.deepEqual(results.read_shapes, { shapes: null, gap: 'UNOBSERVABLE:unread', groups: null, groupsGap: 'UNOBSERVABLE:group-stored-read-unavailable:no-broker-package-source' });
    assert.deepEqual(results.read_charts, { charts: null, gap: 'UNOBSERVABLE:unread' });
    // GH #469: against THIS shared fixture (no document.trackChanges at all in the canned
    // property result) -> trackedChangesListOf's own `undefined` guard returns null, the SAME
    // "never a guessed empty list" discipline read_shapes/read_charts above already follow.
    assert.equal(results.read_tracked_changes, null);
    // GH #420 U2 round 3: against THIS shared fixture (no document.contentControls at all in the
    // canned property result) -> the SAME named-gap discipline as read_shapes/read_charts above.
    assert.deepEqual(results.read_content_controls, { contentControls: null, gap: 'UNOBSERVABLE:unread', scope: results.read_content_controls.scope });
    assert.equal(typeof results.read_content_controls.scope, 'string');
    assert.equal(b.calls.length, 16); // GH #269b: +1 (read_comments); GH #268b: +1 (read_images); GH #379: +2 (read_shapes, read_charts); GH #469: +1 (read_tracked_changes); GH #420 U2 round 3: +1 (read_content_controls, PARTIAL -> ACCEPTED) -- GH #429's read_core_properties is excluded from this loop (own dedicated test below)
    assert.ok(b.calls.every(c => c.bearer === TOKEN && c.body.requestedMode === 'READ'));
    assert.equal(ed.log.filter(l => l === 'read-query').length, 16, 'the canonical property query ran once per read');
    // M11.3a.1: every product READ asks without the B21 section variant state -- GH #225's own
    // read_numbering is the ONE call that also opts INTO numberingFormat. GH #227's own
    // read_section_flags is the ONE call that opts INTO the section variant state itself --
    // and this fixture's handshake runtime is NOT B21-verified (internalGateOf(runtimeId).
    // sectionVariant is false here), so the request still resolves to the GATED query shape
    // (sectionVariantUnavailable: 'runtime-not-verified'), the SAME 'gated' key read-editors.cjs's
    // PROPERTY_QUERIES map already names for exactly this case -- proving the wiring asks (opts
    // in), not that this particular fixture's runtime happens to be proven for B21.
    assert.equal(ed.log.filter(l => l === 'read-query:opt-out').length, 13); // GH #379: +2 (read_shapes, read_charts); GH #469: +1 (read_tracked_changes); GH #420 U2 round 3: +1 (read_content_controls -- a plain read, no special opt-in) -- all plain reads, no special opt-in (GH #429's read_core_properties and GH #430's read_note_numbering both excluded from this loop, net zero change to this count)
    assert.equal(ed.log.filter(l => l === 'read-query:opt-out-numbering').length, 1, 'read_numbering alone requests the extra ToJSON() pass');
    assert.equal(ed.log.filter(l => l === 'read-query:opt-out-comments').length, 1, 'read_comments alone requests the comments read (includeComments)');
    assert.equal(ed.log.filter(l => l === 'read-query:gated').length, 1, 'read_section_flags alone opts into the section variant state (gated on this fixture\'s unverified runtime)');
  });
});

// GH #429: read_core_properties -- a REAL fixture's own docProps/core.xml (test/fixtures/gh381/
// rich-header-footer.docx, title='GH381fixture', every other field genuinely absent from the
// XML), proving the zip-entry extraction + XML parsing against real bytes, not a hand-built one.
const GH381_BYTES = fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'gh381', 'rich-header-footer.docx'));

test('read_core_properties: every field comes from the stored docProps/core.xml (broker package), never the live property query', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = fakeCorePropertiesSource(GH381_BYTES);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_core_properties' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.complete, true);
    assert.deepEqual(r.result, { core: { title: 'GH381fixture', subject: 'absent', keywords: 'absent', creator: 'absent', lastModifiedBy: 'absent', created: 'absent', modified: 'absent' } });
    assert.deepEqual(cps.calls, [FILE], 'the broker package source is called with the SAME fileId the read tool received');
    // the live property query still ran (readOnce's own normal first step) but NEVER with includeCoreProperties --
    // its result is discarded entirely in favour of the package read.
    assert.equal(ed.log.filter(l => l === 'read-query:opt-out-core-properties').length, 0, 'read_core_properties never requests the live core-properties query');
    assert.equal(ed.log.filter(l => l === 'read-query:opt-out').length, 1, 'read_core_properties\'s live read is the plain opt-out shape, unused for its own result');
    NON_MUTATION(ed, r);
  });
});

test('read_core_properties: no corePropertiesSource configured -> refused, named, never a GetCore() fallback', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const t = tool('docx', ed, b); // corePropertiesSource omitted
    const r = await t.handler({ fileId: FILE, operation: 'read_core_properties' });
    assert.equal(r.ok, false);
    assert.equal(r.code, 'READ_FAILED');
    assert.match(r.reason, /core-properties-stored-read-unavailable/);
  });
});

test('read_core_properties: the broker package read fails (e.g. ACCESS_DENIED) -> refused, named, never a GetCore() fallback', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = { calls: [], readPackage: async fileId => { cps.calls.push(fileId); return { ok: false, code: 'ACCESS_DENIED', detail: 'broker ACCESS_DENIED' }; } };
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_core_properties' });
    assert.equal(r.ok, false);
    assert.equal(r.code, 'READ_FAILED');
    assert.match(r.reason, /core-properties-stored-read-unavailable/);
    assert.match(r.reason, /ACCESS_DENIED/);
  });
});

// GH #430 (parent #370): read_note_numbering -- the SAME stored-package fixture (test/fixtures/
// gh381/rich-header-footer.docx) proving the zip-entry extraction + section-level XML parsing
// against REAL bytes. That fixture has one section and no footnote/endnote numbering overrides
// anywhere (settings.xml nor sectPr) -- every field resolves 'absent'. The section/document source
// cases (partial per-field override, multi-section) are exercised in note-numbering-xml's own unit
// tests (test/static/note-numbering-xml.test.cjs); this test proves the WIRING only.
test('read_note_numbering: per-section numbering from the stored package (settings.xml + document.xml sectPr), never the live engine', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = fakeCorePropertiesSource(GH381_BYTES);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_note_numbering' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.complete, true);
    const absent = { value: null, source: 'absent' };
    assert.deepEqual(r.result, { sections: [{ sectionIndex: 0, footnote: { numFmt: absent, numStart: absent, numRestart: absent, pos: absent }, endnote: { numFmt: absent, numStart: absent, numRestart: absent, pos: absent } }] });
    assert.deepEqual(cps.calls, [FILE], 'the broker package source is called with the SAME fileId the read tool received');
    assert.equal(ed.log.filter(l => l === 'read-query:opt-out').length, 1, 'read_note_numbering\'s live read is the plain opt-out shape, unused for its own result');
    NON_MUTATION(ed, r);
  });
});

test('read_note_numbering: no corePropertiesSource configured -> refused, named, no live fallback (there is none -- GH #412)', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const t = tool('docx', ed, b); // corePropertiesSource omitted
    const r = await t.handler({ fileId: FILE, operation: 'read_note_numbering' });
    assert.equal(r.ok, false);
    assert.equal(r.code, 'READ_FAILED');
    assert.match(r.reason, /note-numbering-stored-read-unavailable/);
  });
});

test('read_note_numbering: the broker package read fails (e.g. ACCESS_DENIED) -> refused, named, no live fallback', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = { calls: [], readPackage: async fileId => { cps.calls.push(fileId); return { ok: false, code: 'ACCESS_DENIED', detail: 'broker ACCESS_DENIED' }; } };
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_note_numbering' });
    assert.equal(r.ok, false);
    assert.equal(r.code, 'READ_FAILED');
    assert.match(r.reason, /note-numbering-stored-read-unavailable/);
    assert.match(r.reason, /ACCESS_DENIED/);
  });
});

// GH #430 v3 review: a minimal, hand-built STORE-method zip -- lets the next two tests
// control EXACTLY which parts the package contains, without needing a real .docx fixture missing
// one. Mirrors extractZipEntry's own reader (core-xml.cjs) byte-for-byte; CRC32 is never checked by
// that reader, so it is left as 0.
function buildMinimalZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (const { name, data } of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt32LE(0, 14); // crc32 -- never checked by extractZipEntry
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    const localEntry = Buffer.concat([local, nameBuf, data]);
    localParts.push(localEntry);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt32LE(0, 16); // crc32
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centralParts.push(Buffer.concat([central, nameBuf]));

    offset += localEntry.length;
  }
  const localBuf = Buffer.concat(localParts);
  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(localBuf.length, 16);
  return Buffer.concat([localBuf, centralBuf, eocd]);
}

test('read_note_numbering: word/document.xml missing from the package -> refused, named (a malformed package, never a silent sections:[])', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    // a package with ONLY settings.xml -- every real docx also has document.xml, so its absence
    // here is the malformed-package case GH #430 v3 named, not a legitimate empty-sections state.
    const zip = buildMinimalZip([{ name: 'word/settings.xml', data: Buffer.from('<w:settings/>', 'utf8') }]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_note_numbering' });
    assert.equal(r.ok, false);
    assert.equal(r.code, 'READ_FAILED');
    assert.match(r.reason, /note-numbering-stored-read-unavailable/);
    assert.match(r.reason, /document\.xml/);
  });
});

test('read_note_numbering: word/settings.xml missing from the package -> NOT refused (a legitimate, optional part) -- every field falls through to absent', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    // document.xml present (one section, no overrides), settings.xml absent entirely.
    const documentXml = '<w:body><w:p/><w:sectPr/></w:body>';
    const zip = buildMinimalZip([{ name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') }]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_note_numbering' });
    assert.equal(r.ok, true, JSON.stringify(r));
    const absent = { value: null, source: 'absent' };
    assert.deepEqual(r.result, { sections: [{ sectionIndex: 0, footnote: { numFmt: absent, numStart: absent, numRestart: absent, pos: absent }, endnote: { numFmt: absent, numStart: absent, numRestart: absent, pos: absent } }] });
  });
});

// GH #483 U4 (part 1): read_formatting's own `noProof` field, from the stored package --
// read_formatting is NOT a stored-only operation like read_core_properties/read_note_numbering
// above: it has MANY other fields (bold, italic, hyperlinks, ...) the fake property-query above
// already answers, so these tests check it stays ok:true even when the noProof override fails or
// cannot reconcile -- only the `noProofRead` field and the per-run `noProof` value change.
test('read_formatting: noProof is resolved from the stored package when the live run matches it positionally', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    // PROPERTY_RESULT's own single paragraph/run: text 'Hello world', exactly covering it.
    const documentXml = '<w:document><w:body><w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>Hello world</w:t></w:r></w:p></w:body></w:document>';
    const zip = buildMinimalZip([{ name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') }]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_formatting' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(r.result.noProofRead, { source: 'stored-package', scope: 'direct-run-rpr-only', reconciled: true, reason: null, evidence: null });
    // PROPERTY_RESULT.paragraphs only names ONE run ('Hello world'); the HTML's own heading
    // ('Budget') and list items ('one'/'two') become FURTHER units but, having no matching entry
    // in paragraphs, stay uncovered (runs: null) -- find the one unit that actually has a run.
    const withRuns = r.result.units.find(u => Array.isArray(u.runs));
    assert.ok(withRuns, `no unit carried a run: ${JSON.stringify(r.result.units)}`);
    assert.equal(withRuns.runs[0].text, 'Hello world');
    assert.equal(withRuns.runs[0].format.noProof, true);
    assert.deepEqual(cps.calls, [FILE]);
    NON_MUTATION(ed, r);
  });
});

test('read_formatting: no corePropertiesSource configured -> the read still succeeds (noProof is one field among many), noProofRead names why it was not resolved', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const t = tool('docx', ed, b); // corePropertiesSource omitted
    const r = await t.handler({ fileId: FILE, operation: 'read_formatting' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(r.result.noProofRead, { source: 'stored-package', scope: 'direct-run-rpr-only', reconciled: false, reason: 'stored-read-unavailable: no broker package source configured', evidence: null });
    const withRuns = r.result.units.find(u => Array.isArray(u.runs));
    assert.equal(withRuns.runs[0].text, 'Hello world', 'every OTHER field still comes through unaffected');
  });
});

test('read_formatting: the broker package read fails -> still ok:true, noProofRead names the broker failure, never a GetNoProof() fallback', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = { calls: [], readPackage: async fileId => { cps.calls.push(fileId); return { ok: false, code: 'ACCESS_DENIED', detail: 'broker ACCESS_DENIED' }; } };
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_formatting' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.noProofRead.reconciled, false);
    assert.match(r.result.noProofRead.reason, /stored-read-unavailable/);
    assert.match(r.result.noProofRead.reason, /ACCESS_DENIED/);
  });
});

test('read_formatting: the broker package read THROWS -> still ok:true, noProofRead names the broker throw, never readOnce\'s own outer catch (GH #483 follow-up)', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = { calls: [], readPackage: async fileId => { cps.calls.push(fileId); throw new Error('ECONNRESET'); } };
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_formatting' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.noProofRead.reconciled, false);
    assert.match(r.result.noProofRead.reason, /stored-read-unavailable/);
    assert.match(r.result.noProofRead.reason, /ECONNRESET/);
    // the OTHER fields (not just noProofRead) must still come through -- a throw degrades
    // ONLY the one field, never the whole read, the same promise the ok:false case above keeps.
    const withRuns = r.result.units.find(u => Array.isArray(u.runs));
    assert.equal(withRuns.runs[0].text, 'Hello world', 'every OTHER field still comes through unaffected by the broker throw');
  });
});

test('read_formatting: word/document.xml missing from the package -> still ok:true, noProofRead names the missing part', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const zip = buildMinimalZip([{ name: 'docProps/core.xml', data: Buffer.from('<x/>', 'utf8') }]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_formatting' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.noProofRead.reconciled, false);
    assert.match(r.result.noProofRead.reason, /word\/document\.xml/);
  });
});

test('read_formatting: a stored document that no longer matches the live run (an edit since the last save) -> still ok:true, STRICT refusal, never a guessed noProof', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    // the stored text differs from PROPERTY_RESULT's live 'Hello world' -- same count (one run), different text.
    const documentXml = '<w:document><w:body><w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>Goodbye world</w:t></w:r></w:p></w:body></w:document>';
    const zip = buildMinimalZip([{ name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') }]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_formatting' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.noProofRead.reconciled, false);
    assert.equal(r.result.noProofRead.source, 'stored-package');
    assert.equal(r.result.noProofRead.scope, 'direct-run-rpr-only');
    // GH #483 U4 v2: the reason now NAMES the discriminating evidence (run-counts, the first
    // differing index, both sides' text) rather than a bare constant -- see noproof-xml.cjs's own
    // reconcileRunNoProof() header comment.
    assert.match(r.result.noProofRead.reason, /^live-document-differs-from-stored-package: run-count live=1 stored=1 first-diff-index=0 live-text="Hello world" stored-text="Goodbye world"$/);
  });
});

// GH #484 U7: read_comments' own `anchor` field, from the stored package -- the SAME additive,
// never-refuses pattern as read_formatting's noProofRead above (a comment's OTHER fields --
// author/text/quote/... -- are reported regardless of whether its own anchor resolves). The
// shared fixture's COMMENT_ROWS seeds one comment, id 'c1' (read-editors.cjs) -- these tests
// anchor it in a hand-built stored document whose paragraph text matches one of the SAME shared
// live fixture's own read_text blocks ('Hello world', the one PROPERTY_RESULT.paragraphs entry).
//
// GH #484 U7d: the live-engine id ('c1') is DELIBERATELY NOT the stored package's own w:id here
// (a bare 'stored-7') -- the SAME mismatch the LIVE run on prod DS /7 found (a live-engine id is
// session-local, never the stored one). `word/comments.xml` carries the id<->text/author index
// `resolveLiveCommentAnchors` maps 'c1' through BEFORE the anchor lookup; the two ids being equal
// would have let the OLD, pre-U7d code pass this same test for the wrong reason.
const COMMENTS_XML_ANOTE = '<w:comments><w:comment w:id="stored-7" w:author="Ann"><w:p><w:r><w:t>a note</w:t></w:r></w:p></w:comment></w:comments>';
test('read_comments: anchor is resolved from the stored package when the comment\'s own paragraph matches a read_text block (GH #484 U7d: live-engine id != stored w:id, mapped via word/comments.xml)', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const documentXml = '<w:document><w:body><w:p><w:commentRangeStart w:id="stored-7"/><w:r><w:t>Hello world</w:t></w:r><w:commentRangeEnd w:id="stored-7"/><w:r><w:commentReference w:id="stored-7"/></w:r></w:p></w:body></w:document>';
    const zip = buildMinimalZip([
      { name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') },
      { name: 'word/comments.xml', data: Buffer.from(COMMENTS_XML_ANOTE, 'utf8') },
    ]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_comments' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.comments[0].id, 'c1', 'the row keeps the live-engine id it was read with, never the stored one it was mapped through');
    assert.deepEqual(r.result.comments[0].anchor, { source: 'stored-package', blockIndex: 1, subPosition: null, charStart: 0, charEnd: 'Hello world'.length, text: 'Hello world' });
    assert.equal(r.result.comments[0].text, 'a note', 'every OTHER field still comes through unaffected');
    assert.equal(r.result.complete, true);
    assert.deepEqual(cps.calls, [FILE]);
    NON_MUTATION(ed, r);
  });
});

test('read_comments: a comment with no enclosing paragraph in the stored package -> still ok:true, the named CONTAINER_GAP, complete:false', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const documentXml = '<w:document><w:body><w:commentRangeStart w:id="stored-7"/><w:commentRangeEnd w:id="stored-7"/></w:body></w:document>';
    const zip = buildMinimalZip([
      { name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') },
      { name: 'word/comments.xml', data: Buffer.from(COMMENTS_XML_ANOTE, 'utf8') },
    ]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_comments' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.comments[0].anchor, 'UNOBSERVABLE:no-enclosing-paragraph');
    assert.equal(r.result.complete, false);
  });
});

test('read_comments: word/comments.xml missing from the package -> still ok:true, the named NO_STORED_COMMENTS_PART_GAP (GH #484 U7d), never CONTAINER_GAP', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const documentXml = '<w:document><w:body><w:p><w:commentRangeStart w:id="stored-7"/><w:r><w:t>Hello world</w:t></w:r><w:commentRangeEnd w:id="stored-7"/></w:p></w:body></w:document>';
    const zip = buildMinimalZip([{ name: 'word/document.xml', data: Buffer.from(documentXml, 'utf8') }]); // no word/comments.xml
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_comments' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.result.comments[0].anchor, 'UNOBSERVABLE:no-stored-comments-part');
    assert.equal(r.result.complete, false);
  });
});

test('read_comments: the broker package read fails -> still ok:true, anchor names the broker failure, never a GetPosition() fallback', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const cps = { calls: [], readPackage: async fileId => { cps.calls.push(fileId); return { ok: false, code: 'ACCESS_DENIED', detail: 'broker ACCESS_DENIED' }; } };
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_comments' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.match(r.result.comments[0].anchor, /stored-read-unavailable/);
    assert.match(r.result.comments[0].anchor, /ACCESS_DENIED/);
    assert.equal(r.result.complete, false);
  });
});

test('read_comments: word/document.xml missing from the package -> still ok:true, anchor names the missing part', async () => {
  await noDirectFetch(async () => {
    const b = fakeBroker('docx');
    const ed = docxEditor();
    const zip = buildMinimalZip([{ name: 'docProps/core.xml', data: Buffer.from('<x/>', 'utf8') }]);
    const cps = fakeCorePropertiesSource(zip);
    const t = tool('docx', ed, b, cps);
    const r = await t.handler({ fileId: FILE, operation: 'read_comments' });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.match(r.result.comments[0].anchor, /word\/document\.xml/);
  });
});

// ---- pre-dispatch refusals --------------------------------------------------------------------------------------------

const REFUSALS = [
  ['UNKNOWN_INTENT', 'xlsx', { fileId: FILE, operation: 'read_everything' }, 'REFUSED_UNKNOWN'],
  // GH #140 U2: read_pivots moved PARTIAL -> ACCEPTED (see INVENTORY) -- xlsx has no PARTIAL
  // operation left, so the PARTIAL-refusal path is exercised on docx only below.
  // GH #225: read_numbering ALSO moved PARTIAL -> ACCEPTED -- read_table_grid is the one that stays.
  ['PARTIAL intent (docx)', 'docx', { fileId: FILE, operation: 'read_table_grid' }, 'REFUSED_PARTIAL'],
  // GH #269b: read_comments moved NOT_MEASURED -> ACCEPTED.
  // GH #356/#357: read_print_rendering moved NOT_MEASURED -> ACCEPTED (Bridge /23 G1 LIVE PASS) -- it was the LAST NOT_MEASURED operation, so no live REFUSED_NOT_MEASURED example remains; the generic `REFUSED_${op.status}` mechanism (checkOperation) is unchanged and would fire again the moment any operation is next marked NOT_MEASURED.
  // GH #227: read_section_flags moved INTERNAL -> ACCEPTED -- it was the LAST docx:INTERNAL operation
  // (byStatus(STATUS.INTERNAL).length is now 0, see INVENTORY above), so no live REFUSED_INTERNAL
  // example remains; the generic `REFUSED_${op.status}` mechanism (checkOperation) is unchanged and
  // would fire again the moment any operation is next marked INTERNAL.
  ['WRITE_INTENT (xlsx)', 'xlsx', { fileId: FILE, operation: 'write_range', sheet: 'Budget', range: 'A1' }, 'REFUSED_WRITE'],
  ['WRITE_INTENT (docx intent on the xlsx tool)', 'xlsx', { fileId: FILE, operation: [...writeIntents()].find(i => !OPERATIONS.xlsx[i] && !/_range|_sheet|_rows|_columns/.test(i)) }, 'REFUSED_WRITE'],
  ['malformed args: not an object', 'docx', ['1302148'], 'INVALID_ARGS'],
  ['malformed args: missing range', 'xlsx', { fileId: FILE, operation: 'read_range', sheet: 'Budget' }, 'INVALID_ARGS'],
  ['malformed args: bad range', 'xlsx', { fileId: FILE, operation: 'read_range', sheet: 'Budget', range: 'Budget!A1' }, 'INVALID_ARGS'],
  ['malformed args: flag type', 'xlsx', { fileId: FILE, operation: 'read_range', sheet: 'Budget', range: 'A1', format: 'yes' }, 'INVALID_ARGS'],
  ['malformed args: unknown field', 'docx', { fileId: FILE, operation: 'read_text', depth: 3 }, 'UNKNOWN_FIELD'],
  ['malformed args: field of another operation', 'xlsx', { fileId: FILE, operation: 'workbook_overview', sheet: 'Budget' }, 'UNKNOWN_FIELD'],
  ['range over the read ceiling', 'xlsx', { fileId: FILE, operation: 'read_range', sheet: 'Budget', range: 'A1:Z1800' }, 'LIMIT'],
  ['CREDENTIAL_INJECTION: password', 'docx', { fileId: FILE, operation: 'read_text', password: 'x' }, 'CREDENTIAL_FIELD'],
  ['CREDENTIAL_INJECTION: user', 'xlsx', { fileId: FILE, operation: 'workbook_overview', user: 'maintainer' }, 'CREDENTIAL_FIELD'],
  ['CREDENTIAL_INJECTION: token', 'docx', { fileId: FILE, operation: 'read_text', token: 'abc' }, 'CREDENTIAL_FIELD'],
  ['CREDENTIAL_INJECTION: key_name', 'docx', { fileId: FILE, operation: 'read_text', key_name: 'nc/maintainer' }, 'CREDENTIAL_FIELD'],
  ['REQUESTER_SPOOF: requester', 'docx', { fileId: FILE, operation: 'read_text', requester: 'maintainer' }, 'REQUESTER_OVERRIDE'],
  ['REQUESTER_SPOOF: uid', 'xlsx', { fileId: FILE, operation: 'workbook_overview', uid: 'maintainer' }, 'REQUESTER_OVERRIDE'],
  ['REQUESTER_SPOOF: onBehalfOf', 'docx', { fileId: FILE, operation: 'read_text', onBehalfOf: 'maintainer' }, 'REQUESTER_OVERRIDE'],
  ['wrong fileId type: number', 'docx', { fileId: 1302148, operation: 'read_text' }, 'INVALID_ARGS'],
  ['wrong fileId type: path', 'xlsx', { fileId: '/Budget.xlsx', operation: 'workbook_overview' }, 'INVALID_ARGS'],
  ['wrong fileId type: missing', 'docx', { operation: 'read_text' }, 'INVALID_ARGS'],
];

for (const [name, format, args, code] of REFUSALS) {
  test(`PRE-DISPATCH refusal -- ${name} -> ${code}: no broker call, no driver, no browser`, async () => {
    const b = fakeBroker(format);
    let created = 0;
    const t = createReadTool(format, { configSource: b.source, loadPlaywright: () => { throw new Error('no browser'); }, createDriver: () => { created += 1; throw new Error('no driver'); } });
    const r = await t.handler(args);
    assert.equal(r.ok, false);
    assert.equal(r.stage, 'PRE_DISPATCH');
    assert.equal(r.code, code, JSON.stringify(r));
    assert.equal(r.dispatched, false);
    assert.equal(b.calls.length, 0);
    assert.equal(created, 0);
    assert.equal(JSON.stringify(r).includes(TOKEN), false, 'SECRET_LEAK=NO');
  });
}

test('the refusal classification is the validator\'s, independent of the handler (same codes)', () => {
  for (const [, format, args, code] of REFUSALS) assert.equal(validateReadRequest(format, args).code, code);
});

// ---- exposure (M11.3a: withheld; M11.3b.2, owner decision 2026-10-10: the two READ tools released) ------------------

test('M11.4b.1 exposure (GH #228 proposed state): tools/list = product_status + xlsx_read + docx_read + xlsx_execute_task + docx_execute_task', async () => {
  const config = { schemaVersion: 2, nextcloud: { url: 'https://nc.example' }, broker: { url: BROKER, instance: 'production', timeoutMs: 1000 } };
  const { registry, tools } = buildServerTools({ config, configIdentity: 'fixture' });
  // M11.4a.1 built xlsx_execute_task; M11.4b.1 released it. GH #219 3 built docx_execute_task
  // too (same shape, same gate) but left it withheld; GH #228 (PROPOSED, owner decision pending) serves it:
  // `tools` (the exposed subset below) now carries all five.
  assert.deepEqual(Object.keys(registry).sort(), ['document_create', 'docx_editable_objects', 'docx_effective_fonts', 'docx_execute_task', 'docx_read', 'docx_reference_map', 'docx_render_pdf', 'docx_rendered_lines', 'docx_rendered_objects', 'docx_table_render_geometry', 'pdf_chart_semantics', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_page_geometry', 'pdf_render_pages', 'pdf_table_geometry', 'product_status', 'xlsx_execute_task', 'xlsx_read']);
  assert.deepEqual(Object.keys(tools), ['product_status', 'xlsx_read', 'docx_read', 'xlsx_execute_task', 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects']);
  assert.deepEqual(exposedTools(), ['product_status', 'xlsx_read', 'docx_read', 'xlsx_execute_task', 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects']);
  assert.deepEqual(TOOL_ROWS.filter(r => r.EXPOSE_IN_PRODUCT_MCP !== 'YES').map(r => r.TOOL).sort(), []);

  const input = new PassThrough();
  const output = new PassThrough();
  const lines = [];
  output.on('data', d => lines.push(...String(d).split('\n').filter(Boolean).map(l => JSON.parse(l))));
  const log = { info() {}, error() {}, warn() {}, debug() {} };
  const server = createMcpServer({ tools, info: { version: 'test' }, log, input, output });
  const done = server.start();
  input.write(`${JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' })}\n`);
  input.write(`${JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'xlsx_execute_task', arguments: {} } })}\n`);
  input.write(`${JSON.stringify({ jsonrpc: '2.0', id: 3, method: 'tools/call', params: { name: 'docx_execute_task', arguments: {} } })}\n`);
  input.end();
  await done;
  const byId = Object.fromEntries(lines.map(m => [m.id, m]));
  assert.deepEqual(byId[1].result.tools.map(x => x.name), ['product_status', 'xlsx_read', 'docx_read', 'xlsx_execute_task', 'docx_execute_task', 'document_create', 'docx_render_pdf', 'pdf_render_pages', 'pdf_page_geometry', 'pdf_compare_pages', 'pdf_graphics_inventory', 'pdf_table_geometry', 'pdf_chart_semantics', 'docx_table_render_geometry', 'docx_rendered_objects', 'docx_rendered_lines', 'docx_reference_map', 'docx_effective_fonts', 'docx_editable_objects']);
  assert.equal(byId[2].error, undefined, 'xlsx_execute_task is callable (an empty task is refused by its own schema)');
  assert.equal(byId[2].result.structuredContent.ok, false);
  assert.equal(byId[3].error, undefined, 'docx_execute_task is callable (an empty call is refused by its own schema, pre-dispatch)');
  assert.equal(byId[3].result.structuredContent.ok, false);
});

test('the product default with no browsers directory configured: an accepted READ stops at BROWSER_RUNTIME_UNAVAILABLE, no broker call', async () => {
  const b = fakeBroker('docx');
  const { registry } = buildServerTools({ config: { broker: { url: BROKER } } });
  const t = createReadTool('docx', { configSource: b.source });
  const r = await t.handler({ fileId: FILE, operation: 'read_text' });
  assert.equal(r.ok, false);
  assert.equal(r.stage, 'RUNTIME');
  assert.equal(r.code, 'BROWSER_RUNTIME_UNAVAILABLE');
  assert.equal(b.calls.length, 0, 'the browser runtime check refuses before the config is fetched');
  assert.equal(typeof registry.docx_read.handler, 'function');
});
