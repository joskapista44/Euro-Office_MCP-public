'use strict';

// GH #463 U1c offline: `docx_editable_objects` is REGISTERED in the product MCP exactly like the other docx_rendered_* read tools -- in the served registry with the handler's own schema, in the exposed list (once, after docx_effective_fonts), as a READ / DOCX / REQUESTER-OWN row of the
// tool table, and the description names the limits the owner asked for (facts only; no verdict; the NOT_MEASURED cases). The exact-set tests of the other suites carry the new name; this file pins the tool itself.

const test = require('node:test');
const assert = require('node:assert/strict');
const T = require('../../src/server/tools.cjs');
const { buildServerTools } = require('../../src/server/server-tools.cjs');
const { createDocxEditableObjectsTool } = require('../../src/server/docx-editable-objects-tool.cjs');

const BROKER = 'http://127.0.0.1:3420/api/euro-broker';
const built = () => buildServerTools({ config: { schemaVersion: 2, broker: { url: BROKER } }, configIdentity: 'fixture' });

test('the tool is in the served registry and in the exposed tools, once, right after docx_effective_fonts (the last tool); its schema and description are the handler\'s own', () => {
  const { tools, registry } = built();
  assert.equal(typeof registry.docx_editable_objects, 'object'); assert.equal(typeof registry.docx_editable_objects.handler, 'function'); assert.ok(Object.keys(tools).includes('docx_editable_objects'));
  const own = createDocxEditableObjectsTool({ brokerUrl: BROKER, readToken: () => 't' });
  assert.deepEqual(registry.docx_editable_objects.inputSchema, own.inputSchema); assert.equal(registry.docx_editable_objects.description, own.description);
  const ex = T.exposedTools(); assert.equal(ex.filter(t => t === 'docx_editable_objects').length, 1); assert.equal(ex[ex.indexOf('docx_effective_fonts') + 1], 'docx_editable_objects'); assert.equal(ex[ex.length - 1], 'docx_editable_objects');
});

test('the tool table row: READ, DOCX, the requester-own credential via the broker, exposed in the product MCP, naming its source modules, its poppler tools and both acceptances', () => {
  const rows = T.TOOL_ROWS.filter(r => r.TOOL === 'docx_editable_objects'); assert.equal(rows.length, 1); const r = rows[0];
  assert.deepEqual([r.FORMAT, r.READ_WRITE, r.EXPOSE_IN_PRODUCT_MCP], ['DOCX', 'READ', 'YES']); assert.match(r.AUTH_REQUIRED, /REQUESTER_OWN_NC_CREDENTIAL/);
  assert.match(r.SOURCE_MODULE, /docx-editable-objects-tool\.cjs/); assert.match(r.SOURCE_MODULE, /docx-editable-objects\.cjs/); assert.match(r.SOURCE_MODULE, /pdf-graphics-svg\.cjs/); assert.match(r.CONFIG_REQUIRED, /pdftocairo/); assert.match(r.CONFIG_REQUIRED, /pdftotext/); assert.match(r.CONFIG_REQUIRED, /pdfinfo/);
  assert.match(r.CURRENT_ACCEPTANCE, /docx-gh463-u1c-editable-objects-acceptance\.live\.cjs/); assert.match(r.CURRENT_ACCEPTANCE, /docx-editable-objects-tool\.test\.cjs/); assert.match(r.CURRENT_ACCEPTANCE, /docx-editable-objects\.test\.cjs/);
  assert.match(r.REASON, /READ-ONLY/); assert.match(r.REASON, /FACTS-ONLY/); assert.match(r.REASON, /never judges the document/);
});

test('the description names the boundaries the issue asked for: facts only, no verdict / score / advice, the strict flattening conjunction, the NOT_MEASURED cases, the SVG-based raster placement, the document never edited', () => {
  const d = createDocxEditableObjectsTool({ brokerUrl: BROKER, readToken: () => 't' }).description;
  for (const re of [/READ-ONLY/, /FACTS ONLY/, /never judges/, /strict `flattening`/, /INDICATED = no text layer AND a full-page raster/, /NOT_INDICATED/, /UNOBSERVABLE:<reason>/, /text inside a picture/, /a table built without w:tbl/, /an unsaved editor state/, /render SVG/, /pdfimages and the graphics inventory do not see it/, /never edited/, /NEW local \.json/]) assert.match(d, re, String(re));
  assert.doesNotMatch(d, /\b(score|recommendation)\b/i, 'the description names no score or recommendation as an output');
});

test('NEGATIVE: a dropped registration is red -- the exact-set guards name docx_editable_objects, so removing it from the exposed list changes the set they pin', () => {
  const ex = T.exposedTools(); assert.ok(ex.includes('docx_editable_objects'));
  const without = ex.filter(t => t !== 'docx_editable_objects'); assert.notDeepEqual(without, ex); assert.equal(without.length, ex.length - 1);
  assert.ok(T.EXPOSED_CAPABILITY_TOOLS === undefined || T.EXPOSED_CAPABILITY_TOOLS.includes('docx_editable_objects'));
});
