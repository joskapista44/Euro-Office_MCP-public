'use strict';

/**
 * M11.3a -- the product READ tools `xlsx_read` / `docx_read`: handlers + schemas (owner decision, owner channel
 * 2026-10-09, after the M11.2 closure); M11.3b.2 -- released into the product MCP with the browser runtime, the
 * one-session admission gate and bounded shutdown (owner decision, owner channel 2026-10-10).
 *
 *   MCP arguments -> validated schema (PRE-DISPATCH refusal) -> the M11.2 requester-own broker configSource ->
 *   the existing canonical driver (open READ + readLive + close) -> the existing adapter normalizeInventory ->
 *   a read-only projection of the named operation -> a structured result.
 *
 * No new read engine: the read is the drivers' own readLive and the adapters' own normalizeInventory; this module only
 * validates, routes and projects. Nothing here dispatches a command, saves or force-saves. GH #429's
 * `read_core_properties` is a NAMED exception: its fields come entirely from the STORED package (docProps/core.xml,
 * fetched by the broker's nc-webdav-broker-v2 'get' op with the caller's own token), never the live engine's own
 * GetCore() -- see readOnce's own comment at its read_core_properties branch for the full reasoning.
 *
 * OPERATIONS is the allowlist with its evidence status. Only ACCEPTED operations run; PARTIAL / NOT_MEASURED /
 * INTERNAL operations, the routed WRITE intents and anything unknown are refused before a driver exists.
 *
 * The requester is NOT a tool argument: the identity is the calling agent's own token, resolved by the broker
 * (M11.2). Credential-like and requester-override fields are refused by name, before the unknown-field check.
 *
 * Exposure: the exposure gate (tools.cjs EXPOSED_CAPABILITY_TOOLS) releases exactly these two capability tools since
 * M11.3b.2; the entrypoint registers only `exposedTools()`. The WRITE tools (`*_execute_task`) stay WITHHELD.
 *
 * R2 (READ modularization): this module is the READ tool itself -- the handler (createReadTool), the one live read
 * (readOnce), the ONE product-side driver constructor (productDriver) and the per-format records (FORMATS) -- and it
 * keeps every export it had before. The rest lives in format-scoped modules, loaded on first use:
 *   read-contract.cjs        shared request contract: validation stages, refusals, OPERATIONS (lazy per format), inputSchema
 *   xlsx-read-contract.cjs   XLSX operation catalogue + its range/cell checks
 *   docx-read-contract.cjs   DOCX operation catalogue
 *   read-session.cjs         warm-session reuse, readLive guard stash, dirty-after-read report
 *   xlsx-read.cjs            XLSX readLive request, projections, FORMATS.xlsx
 *   docx-read.cjs            DOCX stored-package enrichment (readOnce's DOCX step), FORMATS.docx
 *   docx-read-projections.cjs DOCX projections (pure)
 * An `xlsx_read` call never loads a DOCX READ module or the DOCX driver, and the other way round.
 */

const { createBrowserRuntime } = require('./browser-runtime.cjs');
const { createSessionGate } = require('./session-gate.cjs');
const { STATUS, OPERATIONS, CREDENTIAL_FIELDS, REQUESTER_FIELDS, writeIntents, validateReadRequest, inputSchema, readFailed } = require('./read-contract.cjs');
const { closeDetail, readWarmSession, READ_GUARDS, readSessionFromGuard, readSessionStateOf } = require('./read-session.cjs');

/** The ONE product-side driver constructor: configSource only (the M11.2 broker source), never url/user/pass.
 * `timeoutMs`/`commandTimeoutMs` are the config file's own `timeouts.openMs`/`timeouts.commandMs` (config.cjs),
 * forwarded verbatim -- `undefined` when the config does not set them, which is the driver's own default. */
function productDriver(format, { configSource, loadPlaywright, timeoutMs, commandTimeoutMs, corePropertiesSource }) {
  if (!configSource || configSource.kind !== 'BROKER') throw new TypeError('a product READ driver needs the broker configSource');
  // R2: each format's driver module is loaded only when a driver of that format is constructed
  if (format === 'xlsx') {
    const { createEuroOfficeXlsxDriver } = require('../drivers/eurooffice/xlsx-driver.cjs');
    return createEuroOfficeXlsxDriver({ configSource, loadPlaywright, timeoutMs, commandTimeoutMs });
  }
  const { createEuroOfficeDocxDriver } = require('../drivers/eurooffice/docx-driver.cjs');
  // GH #480 U4b kor2 (review point 4): additive passthrough -- docx's own
  // enrichObservation needs a broker package transport the write-session driver can call;
  // absent for every caller that does not pass one (xlsx never does; most docx callers do not
  // either), in which case the driver's own readPackage() falls back unchanged.
  return createEuroOfficeDocxDriver({ configSource, loadPlaywright, timeoutMs, commandTimeoutMs, corePropertiesSource });
}

// R2: FORMATS keeps its shape ({ xlsx, docx }, frozen, the SAME record object on every access) but each record is
// loaded from its format module on first access.
const FORMATS = Object.freeze({
  get xlsx() { return require('./xlsx-read.cjs').FORMAT; },
  get docx() { return require('./docx-read.cjs').FORMAT; },
});

/** GH #110: why a read is not complete -- truncation and the inventory's unsupported notes, as 'field: reason'. */
const incompleteReasons = primary => [...(primary.truncated === true ? ['truncated'] : []), ...(typeof primary.richUnobservable === 'string' ? [`rich: ${primary.richUnobservable}`] : []), ...(Array.isArray(primary.unsupported) ? primary.unsupported.map(u => `${u.field}: ${u.reason}`) : [])];

/**
 * One live read on an OPEN driver: readLive -> normalizeInventory -> projection. Never throws.
 *
 * GH #429 / GH #430: read_core_properties and read_note_numbering are the TWO exceptions to "no
 * new read engine" (this file's own header comment) -- after the normal live read, each one's own
 * fields are OVERRIDDEN entirely by a package-level read, done HERE (not through docx adapter.cjs's
 * enrichObservation hook: activating that hook made it run on EVERY docx write's own routine
 * observation too, since `readPackage` is the session's own generic, always-present capability --
 * MEASURED, not guessed, test/acceptance/docx-rewrite-slice.test.cjs's own "no package I/O in the
 * slice" invariant broke; it also tripped the adapter's own transport-boundary gate,
 * test/static/docx-adapter-boundary.test.cjs's `transport-backdoor` rule. core-xml.cjs's / note-
 * numbering-xml.cjs's parse functions are pure and live safely inside the adapter tree; the actual
 * package FETCH happens here, in the server layer, which was never inside that boundary to begin
 * with). For read_core_properties, the live GetCore() value is proven unreliable for
 * lastModifiedBy/modified (U1 LIVE finding); for read_note_numbering, GH #412 LIVE CONFIRMED there
 * is no live read AT ALL (ApiDocument/ApiSection: zero footnote/endnote-numbering methods). Neither
 * is ever used as a fallback if the package read fails -- the whole call refuses, named, instead.
 */
// GH #442 U3: readOnce's own render/bbox/overflow call sites take these as overridable params
// (renderDeps) so a test can replace them without touching the real broker or spawning the real
// pdftotext -- the module-level imports above are the production default.
async function readOnce(f, driver, v, format, corePropertiesSource = null, renderCtx = null, renderDeps = {}) {
  try {
    // GH #429 U3 review: does read_core_properties (and, same reasoning, GH #430's
    // read_note_numbering) need the live engine's own driver.open()/f.read() at all, since every
    // field either one reports is overridden by the package-level read below? INVESTIGATED, NOT
    // removed: `f.read(driver, v)` and the driver.open() that precedes createReadTool's call into
    // readOnce are SHARED machinery for every read operation of this format (admission gate, browser
    // runtime check, warm-session reuse), not something scoped per-operation here -- skipping them for
    // just these two operations would mean restructuring createReadTool's own handler, a separate,
    // larger change outside this patch's scope. The cost today: one extra live round-trip per call,
    // discarded immediately below.
    const r = await f.read(driver, v);
    if (!r || !r.ok) return readFailed((r && r.detail) || 'read failed');
    let primary = f.inventory.normalizeInventory(r.payload);
    if (!primary) return readFailed('the live read produced no inventory');
    // R2: the DOCX-only stored-package enrichment (docx-read.cjs), the SAME step at the SAME place as before the split
    if (format === 'docx') {
      const e = await require('./docx-read.cjs').enrichDocxRead(primary, v, corePropertiesSource, renderCtx, renderDeps);
      if (e.failed) return e.failed;
      primary = e.primary;
    }
    const complete = f.complete(primary);
    // GH #110: an incomplete read says why (the observation's own notes), never a bare complete:false
    const incomplete = complete ? null : incompleteReasons(primary);
    return { ok: true, tool: `${format}_read`, fileId: v.fileId, operation: v.operation, complete, ...(incomplete && incomplete.length ? { incomplete } : {}), result: f.project(primary, v) };
  } catch (e) {
    return readFailed(String((e && e.message) || e));
  }
}

/**
 * createReadTool(format, { configSource, browsersPath, gate, runtime, loadPlaywright, createDriver, reuse }) -> { description, inputSchema, handler(args) }
 *
 * M11.3b.2 request path (each step refuses BEFORE the next one starts):
 *   validate (pre-dispatch: schema, credential/requester fields, operation class)
 *   -> admission: the process-wide session gate (MAX_ACTIVE_SESSIONS_PER_PROCESS=1) -> BUSY, no queue
 *   -> browser runtime check (pinned playwright-core / revision under playwright.path) -> BROWSER_RUNTIME_UNAVAILABLE
 *   -> GH #100 U4c: if `reuse` is wired and enabled, try the held warm session first (readWarmSession.take()) ->
 *      driver open (the broker call happens here) only on a miss -> readLive -> projection ->
 *      a clean call holds the session for the next call (readWarmSession.hold()) instead of closing it ->
 *      any other exit closes it, exactly as before reuse existed -> lease released.
 * `gate`: the product passes ONE gate shared by every tool of the process. `runtime` / `loadPlaywright` / `createDriver`
 * are test seams; the product default is the configured browser runtime and productDriver (broker configSource only).
 * `timeoutMs` / `commandTimeoutMs`: the config file's `timeouts.openMs` / `timeouts.commandMs` (server-tools.cjs),
 * forwarded to the driver constructor on a miss only -- a held warm session (`taken`) already has its own driver,
 * built at ITS OWN open() time, so these have no effect on a reused session.
 */
function createReadTool(format, { configSource, browsersPath, gate = createSessionGate(), runtime = null, loadPlaywright = null, createDriver = productDriver, reuse = null, timeoutMs, commandTimeoutMs, corePropertiesSource = null, renderCtx = null } = {}) {
  const f = FORMATS[format];
  const rt = runtime || (loadPlaywright ? { check: () => ({ ok: true }), load: loadPlaywright } : createBrowserRuntime({ browsersPath }));
  return {
    description: `Read-only ${format.toUpperCase()} read of a Nextcloud file as the calling requester (own credential via the broker). Accepted read operations only; never writes or saves.`,
    inputSchema: inputSchema(format),
    async handler(args) {
      const v = validateReadRequest(format, args);
      if (!v.ok) return v;
      const lease = gate.tryEnter();
      if (!lease) return Object.freeze({ ok: false, stage: 'ADMISSION', code: 'BUSY', reason: `an editor session is active (MAX_ACTIVE_SESSIONS_PER_PROCESS=${gate.max}); retry after it closes`, dispatched: false });
      try {
        const ready = rt.check();
        if (!ready.ok) return { ok: false, stage: 'RUNTIME', code: ready.code || 'BROWSER_RUNTIME_UNAVAILABLE', reason: ready.detail, dispatched: false };
        const warm = readWarmSession(reuse, configSource, v.fileId, lease);
        const taken = warm ? await warm.take() : null;
        let driver; let session;
        if (taken) {
          driver = taken.driver;
          session = { openedAt: taken.openedAt, calls: taken.calls + 1, opened: taken.opened };
        } else {
          driver = createDriver(format, { configSource, loadPlaywright: rt.load, timeoutMs, commandTimeoutMs });
          lease.track(driver);
          const opened = (await driver.open({ fileId: v.fileId, operation: 'READ' })) || {};
          // GH #431 U2: `diagnostics` (the review decision #1) is additive and ONLY appears here --
          // a successful open's shape is unchanged. `null` when the driver's open() never produced one
          // (diagnosticsEnabled:false, or a path that could not build one -- never guessed into {}).
          if (!opened.ok) return { ok: false, stage: 'OPEN', code: opened.code || 'OPEN_FAILED', reason: opened.detail || 'open failed', dispatched: false, diagnostics: opened.diagnostics || null };
          session = { openedAt: Date.now(), calls: 1, opened: { operation: 'READ', id: opened.id, frame: opened.frame || null, apiWhere: opened.apiWhere || null } };
        }
        let cleanBefore;
        if (format === 'docx' && driver && typeof driver.canSave === 'function') { try { const b = await driver.canSave(); cleanBefore = b && b.ok === true && typeof b.canSave === 'boolean' ? b.canSave : null; } catch (_e) { cleanBefore = null; } }
        const out = await readOnce(f, driver, v, format, corePropertiesSource, renderCtx);
        // READ-REWRITES-STORED U4: MEASURE whether the read script left the editor DIRTY -- LIVE (prod DS, 2026-11-23) the readLive script alone (PROPERTY_QUERY) marks a document with a floating wps shape
        // dirty (canSave true after the call, false before), and the DS then RE-SAVES the whole package on close. U6: a dirty-after-clean-before read is UNDONE (asc_undoAllChanges, LIVE-measured U5 P6h) and `prevented` is true ONLY when the second canSave is false.
        if (format === 'docx' && out && out.ok === true) { const rs = await readSessionStateOf(driver, cleanBefore === undefined ? undefined : { before: cleanBefore, guard: READ_GUARDS.get(driver) }); if (rs) out.readSession = rs; }
        // only a call whose read actually SUCCEEDED may be offered back --
        // a failed read closes, exactly as a failed write never reaches endCallKeepingSession.
        if (warm && out.ok === true && (await warm.hold(driver, session))) {
          out.close = null; // held, not closed -- the next call's take()/open() carries the real close outcome, if any
        } else {
          out.close = closeDetail(await driver.close().catch(e => ({ detail: String((e && e.message) || e) })));
        }
        return out;
      } finally {
        lease.release();
      }
    },
  };
}

// readOnce/FORMATS: GH #76, the optional product-side verifyStoredContent (write-tools.cjs) opens its own
// targeted read on an independently-opened driver -- exported so it calls the SAME read path this tool
// uses, not a second one.
module.exports = { readSessionFromGuard, readSessionStateOf, OPERATIONS, STATUS, validateReadRequest, inputSchema, createReadTool, productDriver, writeIntents, CREDENTIAL_FIELDS, REQUESTER_FIELDS, readOnce, FORMATS };
// R2: the format-specific exports stay available here (every existing consumer keeps working unchanged), each loaded
// from its own module only when it is first read.
const LAZY_EXPORTS = {
  cellFormatProjection: () => require('./docx-read-projections.cjs').cellFormatProjection,
  xlsxRequest: () => require('./xlsx-read.cjs').xlsxRequest,
  readRange: () => require('./xlsx-read.cjs').readRange,
  XLSX_PROJECTIONS: () => require('./xlsx-read.cjs').XLSX_PROJECTIONS,
  DOCX_PROJECTIONS: () => require('./docx-read-projections.cjs').DOCX_PROJECTIONS,
  trackChangesContextOf: () => require('../adapters/docx/inventory.cjs').trackChangesContextOf,
  revisionInfoOf: () => require('./docx-read-projections.cjs').revisionInfoOf,
  trackChangesSummaryOf: () => require('./docx-read-projections.cjs').trackChangesSummaryOf,
  trackChangesViewsOf: () => require('./docx-read-projections.cjs').trackChangesViewsOf,
  locatedRevisionsOf: () => require('./docx-read-projections.cjs').locatedRevisionsOf,
  protectionSummaryOf: () => require('./docx-read-projections.cjs').protectionSummaryOf,
  trackedChangesListOf: () => require('../adapters/docx/inventory.cjs').trackedChangesListOf,
  locateChangeBlock: () => require('../adapters/docx/inventory.cjs').locateChangeBlock,
  derivedChangeIdentifier: () => require('../adapters/docx/inventory.cjs').derivedChangeIdentifier,
  tocSummaryOf: () => require('./docx-read-projections.cjs').tocSummaryOf,
};
for (const [name, load] of Object.entries(LAZY_EXPORTS)) Object.defineProperty(module.exports, name, { enumerable: true, get: load });
