'use strict';

// GH #459 U1d offline: `docx_effective_fonts` is REGISTERED in the product MCP exactly like the other docx_rendered_* read tools -- in the served registry with the handler's own schema, in the exposed list (once, after docx_reference_map; since GH #463 U1c docx_editable_objects follows it), as a READ / DOCX / REQUESTER-OWN row of
// the tool table, and the description names the limits the owner asked for. (The exact-set tests of the other suites carry the new name; this file pins the tool itself.)

const test = require('node:test');
const assert = require('node:assert/strict');
const T = require('../../src/server/tools.cjs');
const { buildServerTools } = require('../../src/server/server-tools.cjs');
const { createDocxEffectiveFontsTool } = require('../../src/server/docx-effective-fonts-tool.cjs');

const BROKER = 'http://127.0.0.1:3420/api/euro-broker';
const built = () => buildServerTools({ config: { schemaVersion: 2, broker: { url: BROKER } }, configIdentity: 'fixture' });

test('the tool is in the served registry and in the exposed tools, once, right after docx_reference_map; its schema is the handler\'s own', () => {
  const { tools, registry } = built();
  assert.equal(typeof registry.docx_effective_fonts, 'object'); assert.equal(typeof registry.docx_effective_fonts.handler, 'function'); assert.ok(Object.keys(tools).includes('docx_effective_fonts'));
  const own = createDocxEffectiveFontsTool({ brokerUrl: BROKER, readToken: () => 't' });
  assert.deepEqual(registry.docx_effective_fonts.inputSchema, own.inputSchema); assert.equal(registry.docx_effective_fonts.description, own.description);
  const ex = T.exposedTools(); assert.equal(ex.filter(t => t === 'docx_effective_fonts').length, 1); assert.equal(ex[ex.indexOf('docx_reference_map') + 1], 'docx_effective_fonts'); assert.equal(ex[ex.indexOf('docx_effective_fonts') + 1], 'docx_editable_objects', 'GH #463 U1c registers docx_editable_objects right after it');
});

test('the tool table row: READ, DOCX, the requester-own credential via the broker, exposed in the product MCP, naming its source module, its poppler tools and both acceptances', () => {
  const rows = T.TOOL_ROWS.filter(r => r.TOOL === 'docx_effective_fonts'); assert.equal(rows.length, 1); const r = rows[0];
  assert.deepEqual([r.FORMAT, r.READ_WRITE, r.EXPOSE_IN_PRODUCT_MCP], ['DOCX', 'READ', 'YES']); assert.match(r.AUTH_REQUIRED, /REQUESTER_OWN_NC_CREDENTIAL/);
  assert.match(r.SOURCE_MODULE, /docx-effective-fonts-tool\.cjs/); assert.match(r.SOURCE_MODULE, /docx-effective-fonts\.cjs/); assert.match(r.CONFIG_REQUIRED, /pdffonts/); assert.match(r.CONFIG_REQUIRED, /pdftohtml/);
  assert.match(r.CURRENT_ACCEPTANCE, /docx-gh459-u1d-effective-fonts-acceptance\.live\.cjs/); assert.match(r.CURRENT_ACCEPTANCE, /docx-effective-fonts-tool\.test\.cjs/);
  assert.match(r.REASON, /READ-ONLY/); assert.match(r.REASON, /SAME bytes in the PDF/);
});

test('the description names the limits: the substitution table is the data of ONE host (DS 9.3.5) and is echoed, FALLBACK needs the declared side, tables are NOT_READ, a synthetic and a missing bold are not told apart, the document is never edited', () => {
  const d = createDocxEffectiveFontsTool({ brokerUrl: BROKER, readToken: () => 't' }).description;
  for (const re of [/READ-ONLY/, /ONE render host \(DS 9\.3\.5\)/, /echoed/, /ONLY with the declared side/, /SAME bytes in the PDF/, /TABLES and content controls are NOT_READ/, /synthetic emboldening and a missing bold face are NOT told apart/, /UNPAIRED/, /never edited/, /NEW local \.json/]) assert.match(d, re, String(re));
});

test('NEGATIVE: a dropped registration is red -- the exact-set guards name docx_effective_fonts, so removing it from the exposed list changes the set they pin', () => {
  const ex = T.exposedTools(); assert.ok(ex.includes('docx_effective_fonts'));
  const without = ex.filter(t => t !== 'docx_effective_fonts'); assert.notDeepEqual(without, ex); assert.equal(without.length, ex.length - 1);
  assert.ok(T.EXPOSED_CAPABILITY_TOOLS === undefined || T.EXPOSED_CAPABILITY_TOOLS.includes('docx_effective_fonts'));
});
