'use strict';

/**
 * Product tool registry. The existing exposure gate is authoritative.
 * Tool objects are memoized and constructed on first access; selected profile
 * tools are the only ones accessed when building the served tool map.
 * Some shared catalogue imports remain eager (see architecture audit).
 * The default FULL profile preserves the existing MCP tool contract.
 */

const { productStatus } = require('./product-status.cjs');
const { exposedTools } = require('./tools.cjs');
const { createBrokerConfigSource } = require('./broker-config-source.cjs');
const { createNcWebdavV2Source } = require('./nc-webdav-v2-source.cjs'); // GH #429: read_core_properties only
const createReadTool = (...args) => require('./read-tools.cjs').createReadTool(...args);
const { createSessionGate } = require('./session-gate.cjs');
const { createSessionRegistry, sessionReuseConfig } = require('./session-registry.cjs');
const createWriteTool = (...args) => require('./write-tools.cjs').createWriteTool(...args);
const createDocxWriteTool = (...args) => require('./docx-write-tools.cjs').createDocxWriteTool(...args);
const createDocumentCreateTool = (...args) => require('./document-create-tool.cjs').createDocumentCreateTool(...args);
const createDocxRenderPdfTool = (...args) => require('./docx-render-pdf-tool.cjs').createDocxRenderPdfTool(...args);
const defaultTokenFn = (...args) => require('./docx-render-pdf-tool.cjs').defaultTokenFn(...args);
const createPdfRenderPagesTool = (...args) => require('./pdf-render-pages-tool.cjs').createPdfRenderPagesTool(...args);
const createPdfPageGeometryTool = (...args) => require('./pdf-page-geometry-tool.cjs').createPdfPageGeometryTool(...args);
const createPdfComparePagesTool = (...args) => require('./pdf-compare-pages-tool.cjs').createPdfComparePagesTool(...args);
const createPdfGraphicsInventoryTool = (...args) => require('./pdf-graphics-inventory-tool.cjs').createPdfGraphicsInventoryTool(...args);
const createPdfTableGeometryTool = (...args) => require('./pdf-table-geometry-tool.cjs').createPdfTableGeometryTool(...args);
const createPdfChartSemanticsTool = (...args) => require('./pdf-chart-semantics-tool.cjs').createPdfChartSemanticsTool(...args);
const createDocxTableRenderGeometryTool = (...args) => require('./docx-table-render-geometry-tool.cjs').createDocxTableRenderGeometryTool(...args);
const createDocxRenderedObjectsTool = (...args) => require('./docx-rendered-objects-tool.cjs').createDocxRenderedObjectsTool(...args);
const createDocxRenderedLinesTool = (...args) => require('./docx-rendered-lines-tool.cjs').createDocxRenderedLinesTool(...args);
const createDocxReferenceMapTool = (...args) => require('./docx-reference-map-tool.cjs').createDocxReferenceMapTool(...args);
const createDocxEffectiveFontsTool = (...args) => require('./docx-effective-fonts-tool.cjs').createDocxEffectiveFontsTool(...args);
const createDocxEditableObjectsTool = (...args) => require('./docx-editable-objects-tool.cjs').createDocxEditableObjectsTool(...args);
const os = require('node:os');
const fs = require('node:fs'); // GH #442 U3: read_shapes' own renderCtx.fs/token (defaultTokenFn)

/**
 * GH #219 3: DOCX_SESSION_REUSE (default OFF) -- a SEPARATE switch from EURO_MCP_SESSION_REUSE.
 * docx-driver.cjs gained the GH #100 U1/U3 surface in GH #220 1b (release/resetForNextCall/health/
 * documentKey, mirroring xlsx-driver.cjs), so wiring docx onto the SAME `sessions` registry
 * xlsx already uses is now structurally safe -- but it is NOT the same decision as "the registry
 * is enabled": `EURO_MCP_SESSION_REUSE=1` is already a LIVE, owner-GO'd production switch for
 * xlsx (docs/GH100-SESSION-REUSE-DESIGN.md section 6); turning docx reuse on as an unannounced
 * side effect of that flag would change `docx_read`'s (already EXPOSED, already LIVE) behaviour
 * without its own decision. `EURO_MCP_DOCX_SESSION_REUSE` must ALSO be '1' -- either switch OFF
 * (the default) leaves docx byte-identical to before this unit: no take()/hold(), no extra
 * config fetch, every call opens and closes its own session.
 */
const DOCX_SESSION_REUSE_ENV = 'EURO_MCP_DOCX_SESSION_REUSE';

/**
 * buildServerTools({ config, configIdentity, readTool, writeTool }) -> { registry, tools, gate, sessions }. `readTool` / `writeTool`: test seam options.
 * M11.3b.2: ONE session gate per process, shared by xlsx_read and docx_read (MAX_ACTIVE_SESSIONS_PER_PROCESS=1); the
 * browser runtime comes from config `playwright.path`.
 */
function buildServerTools({ config, configIdentity, readTool = {}, writeTool = {}, log = null, env = process.env, profile = 'full' } = {}) {
  const b = (config && config.broker) || {};
  const configSource = createBrokerConfigSource({ brokerUrl: b.url, instance: b.instance, timeoutMs: b.timeoutMs });
  // GH #429: the SAME broker host, a DIFFERENT path (nc-webdav-broker-v2's own 'get' op) -- used
  // ONLY by docx_read's read_core_properties (server-tools.cjs is the one place that constructs
  // this; the family/adapter layer never builds its own broker client).
  const corePropertiesSource = createNcWebdavV2Source({ brokerUrl: b.url, instance: b.instance, timeoutMs: b.timeoutMs });
  // config.cjs validates timeouts.openMs/commandMs (positive integer) but, before this, nothing read them back:
  // forwarded to the driver constructor as timeoutMs/commandTimeoutMs on a miss only -- undefined when the config
  // does not set them, which is the driver's own default (unchanged behaviour for every config that omits this key).
  const t = (config && config.timeouts) || {};
  const driverTimeouts = { timeoutMs: t.openMs, commandTimeoutMs: t.commandMs };
  const gate = readTool.gate || createSessionGate();
  // GH #100 U2: the warm-session registry. OFF unless the switch AND its three limits are set; nothing holds or takes a session before U4.
  const sessions = createSessionRegistry(sessionReuseConfig(env), { log });
  const browsersPath = config && config.playwright ? config.playwright.path : undefined;
  // GH #100 U4b: what a warm WRITE session is bound to. One process = one requester (the broker derives it from the process's own token), so the
  // principal is the process uid; the signature pins the broker route, the instance and the open mode.
  const principal = typeof process.getuid === 'function' ? String(process.getuid()) : os.userInfo().username;
  const reuse = {
    registry: sessions,
    principal,
    configSignature: `${b.instance || 'production'}|${b.url || ''}|WRITE`,
  };
  // GH #219 3: docx's OWN reuse object, on the SAME shared registry (`sessions`) -- but gated by its
  // OWN switch (see DOCX_SESSION_REUSE_ENV above), and with a configSignature that carries `|docx|`,
  // a format DISCRIMINATOR the xlsx signature above does not need and does not get (docs/
  // GH220-DOCX-WRITE-LIFECYCLE-DESIGN.md section 4: `sessionKey` itself has no format component --
  // a Nextcloud fileId is unique per file regardless of format, so the key is DERIVED-safe without
  // one; this discriminator is a zero-cost defensive margin, not a correctness requirement, added
  // here because this is the first unit that actually shares `sessions` across both formats).
  const docxReuseOn = sessions.enabled === true && env[DOCX_SESSION_REUSE_ENV] === '1';
  const docxReuse = docxReuseOn ? { registry: sessions, principal, configSignature: `${b.instance || 'production'}|${b.url || ''}|docx|WRITE` } : null;
  // Construct a handler only when its registry property is accessed. Full profile preserves
  // the exact schema and tool order; narrower profiles avoid creating unrelated handlers.
  const toolCache = new Map();
  const cachedTool = (name, factory) => {
    if (!toolCache.has(name)) toolCache.set(name, factory());
    return toolCache.get(name);
  };
  const effectiveFonts = () => cachedTool('docx_effective_fonts',
    () => createDocxEffectiveFontsTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) }));
  const registry = {
    product_status: {
      description: 'Read-only Euro-Office_MCP product status: identity, artifact, config schema, DS Bridge handshake, lifecycle gate, dependencies. Returns no secrets.',
      inputSchema: { type: 'object', properties: {}, additionalProperties: false },
      handler: () => productStatus({ config, configIdentity }),
    },
    // GH #100 U4c: the SAME reuse object as xlsx_execute_task below -- the same key (principal +
    // configSignature), so a read and a write on the same file contend for the ONE held slot
    // instead of evicting each other (docs/GH100-U4C-READ-REUSE-DESIGN.md sec. 3).
    get xlsx_read() { return cachedTool('xlsx_read', () => createReadTool('xlsx', { configSource, browsersPath, reuse, ...driverTimeouts, ...readTool, gate })); },
    // GH #219 3: docx_read now ALSO carries a reuse object -- `docxReuse`, which is `null` unless
    // BOTH switches are on (see DOCX_SESSION_REUSE_ENV above). With either OFF (today's default),
    // `reuse: null` is byte-identical to this tool's shape before this unit: no take()/hold(), no
    // extra config fetch. docx_read and docx_execute_task share THIS SAME `docxReuse` object (the
    // SAME key), the GH #100 U4c read/write contention design, now extended to docx.
    // GH #442 U3: read_shapes' own opt-in renderOverflow -- the SAME {brokerUrl, instance, timeoutMs}
    // docx_render_pdf is built from below, PLUS the SAME token resolution (defaultTokenFn) and the
    // ALREADY-CONSTRUCTED corePropertiesSource reused as the render's own ncSource (its readPackage
    // is the exact shape renderToBytes's own fetchSource expects) -- no second broker client built.
    get docx_read() { return cachedTool('docx_read', () => createReadTool('docx', { configSource, browsersPath, reuse: docxReuse, ...driverTimeouts, ...readTool, gate, corePropertiesSource: readTool.corePropertiesSource || corePropertiesSource,
      renderCtx: readTool.renderCtx || { brokerUrl: b.url, instance: b.instance, timeoutMs: b.timeoutMs, fetchImpl: (...a) => globalThis.fetch(...a), fs: require('node:fs'), token: defaultTokenFn(env, require('node:fs')), ncSource: corePropertiesSource } })); },
    // M11.4a.1 handler + schema, M11.4a.2 canonical executor wiring (the SAME session gate as the READ tools) -- built but
    // WITHHELD: not in exposedTools(), so neither listed nor callable. There is no DOCX WRITE handler (DOCX_WRITE_ACCEPTED is empty).
    // GH #76: each write's phase timings go to the per-UID log (numbers only), so a slow call can be broken down afterwards
    get xlsx_execute_task() { return cachedTool('xlsx_execute_task', () => createWriteTool('xlsx', { configSource, browsersPath, reuse, ...driverTimeouts, ...(log ? { onTiming: ti => log.info('xlsx_execute_task timing', ti) } : {}), ...writeTool, gate })); },
    // GH #219 3: docx_execute_task BUILT here (the handler object exists, fully wired -- the SAME
    // session gate, broker configSource and now, if both switches are on, the SAME warm-session
    // registry as docx_read) but WITHHELD exactly the way xlsx_execute_task was before M11.4b.1:
    // `registry.docx_execute_task` exists, but `tools.cjs`'s EXPOSED_CAPABILITY_TOOLS does not name
    // it, so `tools` (the exposed subset below) never includes it -- tools/list omits it, tools/call
    // answers "Unknown tool". Releasing it is `tools.cjs`'s own decision (test/static/
    // tool-exposure-exact-set-guard.test.cjs), NOT this unit's -- unchanged by this diff.
    // GH #483 U4 (part 3): corePropertiesSource wired in the SAME way as docx_read above -- the
    // noProof-dropped warning's own pre-write stored read uses it (docx-write-tools.cjs's
    // countStoredNoProofMarks), never a new broker capability.
    // GH #458 U1b: format_text's opt-in `fontCheck: 'render'` reads the SAVED document through the SAME #459 handler docx_effective_fonts is registered with (no second render path)
    get docx_execute_task() { return cachedTool('docx_execute_task', () => createDocxWriteTool({ configSource, browsersPath, reuse: docxReuse, ...driverTimeouts, ...writeTool, gate, corePropertiesSource: writeTool.corePropertiesSource || corePropertiesSource, fontCheckSource: writeTool.fontCheckSource || (a => effectiveFonts().handler({ fileId: a.fileId })) })); },
    // GH #305: a NEW document via DocBuilder (broker ds_job) to a local or a Nextcloud target; no editor session, so no gate
    get document_create() { return cachedTool('document_create', () => createDocumentCreateTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    // GH #460 U3: a READ-ONLY render of a SAVED docx (by fileId) to a PDF via DocBuilder (ROUTE_II), to a
    // LOCAL target; no editor session, so no gate (the SAME shape document_create's own wiring uses above).
    get docx_render_pdf() { return cachedTool('docx_render_pdf', () => createDocxRenderPdfTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    // GH #461 / #435 U4: READ-ONLY views of a reference PDF or a saved docx (the requester's own NC read, poppler on this host); no editor session, so no gate (same shape as docx_render_pdf)
    get pdf_render_pages() { return cachedTool('pdf_render_pages', () => createPdfRenderPagesTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get pdf_page_geometry() { return cachedTool('pdf_page_geometry', () => createPdfPageGeometryTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get pdf_compare_pages() { return cachedTool('pdf_compare_pages', () => createPdfComparePagesTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get pdf_graphics_inventory() { return cachedTool('pdf_graphics_inventory', () => createPdfGraphicsInventoryTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get pdf_table_geometry() { return cachedTool('pdf_table_geometry', () => createPdfTableGeometryTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get pdf_chart_semantics() { return cachedTool('pdf_chart_semantics', () => createPdfChartSemanticsTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get docx_table_render_geometry() { return cachedTool('docx_table_render_geometry', () => createDocxTableRenderGeometryTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get docx_rendered_objects() { return cachedTool('docx_rendered_objects', () => createDocxRenderedObjectsTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get docx_rendered_lines() { return cachedTool('docx_rendered_lines', () => createDocxRenderedLinesTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get docx_reference_map() { return cachedTool('docx_reference_map', () => createDocxReferenceMapTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
    get docx_effective_fonts() { return effectiveFonts(); },
    // GH #463 U1c: a READ-ONLY, facts-only inventory of the object kinds of a SAVED docx and the per-page raster / text indicators of its render; no editor session, so no gate (the SAME shape docx_effective_fonts uses above)
    get docx_editable_objects() { return cachedTool('docx_editable_objects', () => createDocxEditableObjectsTool({ brokerUrl: b.url, instance: b.instance, ...(b.timeoutMs ? { timeoutMs: b.timeoutMs } : {}) })); },
  };
  const { selectProfileTools, restrictCreateTool } = require('./profiles.cjs');
  const visible = profile === 'core' ? ['product_status'] : selectProfileTools(exposedTools(), profile);
  const tools = Object.fromEntries(visible.map(n => [n, n === 'document_create' ? restrictCreateTool(registry[n], profile) : registry[n]]));
  return { registry, tools, gate, sessions };
}

module.exports = { buildServerTools };
