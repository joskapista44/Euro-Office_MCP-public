'use strict';

/**
 * R2 (READ modularization) boundaries, measured in a FRESH Node process each (require.cache starts empty):
 *  - an XLSX read (validation, inputSchema, a read through the real READ handler on the repository's fake XLSX driver)
 *    loads no DOCX READ module, no DOCX adapter and no DOCX driver -- and the other way round for a DOCX read;
 *  - read-tools.cjs keeps EVERY export it had before the split (the same 28 names), the format-specific ones resolve
 *    to the owning module's own value, FORMATS / OPERATIONS keep their frozen { xlsx, docx } shape and FORMATS returns
 *    the SAME record object on every access (write-tools.cjs / docx-write-tools.cjs pass FORMATS.<format> to readOnce);
 *  - merely requiring read-tools.cjs (what write-tools.cjs does at load time) loads neither format's READ module.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const path = require('node:path');

const ROOT = path.resolve(__dirname, '..', '..');
const run = script => {
  const r = cp.spawnSync(process.execPath, ['-e', script], { cwd: ROOT, encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  return JSON.parse(r.stdout);
};
const LOADED = `const loaded = () => Object.keys(require.cache).filter(k => k.includes('/src/')).map(k => k.slice(k.indexOf('/src/') + 1));
const group = l => ({ docxRead: l.filter(x => /^src\\/server\\/docx-(read|section-projections)/.test(x)), xlsxRead: l.filter(x => /^src\\/server\\/xlsx-read/.test(x)),
  docxAdapters: l.filter(x => x.startsWith('src/adapters/docx/')).length, xlsxAdapters: l.filter(x => x.startsWith('src/adapters/xlsx/')).length,
  docxDriver: l.filter(x => x.startsWith('src/drivers/eurooffice/docx-driver')).length, xlsxDriver: l.filter(x => x.startsWith('src/drivers/eurooffice/xlsx-driver')).length });`;

test('requiring read-tools.cjs alone (write-tools.cjs does it at load time) loads neither format\'s READ implementation', () => {
  const g = run(`${LOADED} require('./src/server/read-tools.cjs'); process.stdout.write(JSON.stringify(group(loaded())));`);
  assert.deepEqual([g.docxRead, g.xlsxRead, g.docxAdapters, g.xlsxAdapters, g.docxDriver, g.xlsxDriver], [[], [], 0, 0, 0, 0]);
});

test('an xlsx_read call loads no DOCX READ module, no DOCX adapter and no DOCX driver', () => {
  const g = run(`${LOADED}
    const rt = require('./src/server/read-tools.cjs');
    const x = require('./test/fakes/fake-xlsx-driver.cjs'); // loads only src/core + src/adapters/xlsx (nothing DOCX), so nothing is excluded below
    const FILE = '1302148';
    const store = x.createStore([{ name: 'S', cells: { A1: { v: '1', count: 1 } }, merges: [] }]);
    const tool = rt.createReadTool('xlsx', { configSource: { kind: 'BROKER' }, loadPlaywright: () => ({ ok: true }), createDriver: () => x.createFakeXlsxDriver(store, {}) });
    rt.inputSchema('xlsx'); rt.validateReadRequest('xlsx', { fileId: FILE, operation: 'read_range', sheet: 'S', range: 'A1:A1' });
    tool.handler({ fileId: FILE, operation: 'read_range', sheet: 'S', range: 'A1:A1' }).then(r => {
      process.stdout.write(JSON.stringify({ ok: r.ok, ...group(loaded()) }));
    });`);
  assert.equal(g.ok, true);
  assert.deepEqual(g.docxRead, [], 'no src/server/docx-read*.cjs');
  assert.equal(g.docxAdapters, 0, 'no src/adapters/docx/*');
  assert.equal(g.docxDriver, 0, 'no DOCX driver');
  assert.deepEqual(g.xlsxRead.sort(), ['src/server/xlsx-read-contract.cjs', 'src/server/xlsx-read.cjs'], 'POSITIVE CONTROL: the XLSX READ modules did load');
});

test('a docx_read call loads no XLSX READ module, no XLSX adapter and no XLSX driver', () => {
  const g = run(`${LOADED}
    const rt = require('./src/server/read-tools.cjs');
    const d = require('./test/fakes/fake-docx-driver.cjs'); // loads nothing XLSX, so nothing is excluded below
    const FILE = '1302148';
    const store = d.createStore([{ text: 'Body', props: {} }], { doc: { sections: [] } });
    const tool = rt.createReadTool('docx', { configSource: { kind: 'BROKER' }, loadPlaywright: () => ({ ok: true }), createDriver: () => d.createFakeDocxDriver(store, {}) });
    rt.inputSchema('docx'); rt.validateReadRequest('docx', { fileId: FILE, operation: 'read_text' });
    tool.handler({ fileId: FILE, operation: 'read_text' }).then(r => {
      process.stdout.write(JSON.stringify({ ok: r.ok, ...group(loaded()) }));
    });`);
  assert.equal(g.ok, true);
  assert.deepEqual(g.xlsxRead, [], 'no src/server/xlsx-read*.cjs');
  assert.equal(g.xlsxDriver, 0, 'no XLSX driver');
  assert.equal(g.xlsxAdapters, 0, 'no src/adapters/xlsx/*');
  assert.ok(g.docxRead.includes('src/server/docx-read.cjs') && g.docxRead.includes('src/server/docx-read-projections.cjs'), 'POSITIVE CONTROL: the DOCX READ modules did load');
});

test('read-tools.cjs keeps every pre-split export; format-specific exports are the owning module\'s own values', () => {
  const rt = require('../../src/server/read-tools.cjs');
  const BEFORE_R2 = ['readSessionFromGuard', 'readSessionStateOf', 'cellFormatProjection', 'OPERATIONS', 'STATUS', 'validateReadRequest', 'inputSchema', 'createReadTool',
    'productDriver', 'xlsxRequest', 'writeIntents', 'CREDENTIAL_FIELDS', 'REQUESTER_FIELDS', 'readOnce', 'FORMATS', 'readRange', 'XLSX_PROJECTIONS', 'DOCX_PROJECTIONS',
    'trackChangesContextOf', 'revisionInfoOf', 'trackChangesSummaryOf', 'trackChangesViewsOf', 'locatedRevisionsOf', 'protectionSummaryOf', 'trackedChangesListOf',
    'locateChangeBlock', 'derivedChangeIdentifier', 'tocSummaryOf'];
  assert.deepEqual(Object.keys(rt).sort(), [...BEFORE_R2].sort());
  for (const k of BEFORE_R2) assert.notEqual(rt[k], undefined, k);
  const xr = require('../../src/server/xlsx-read.cjs'); const dp = require('../../src/server/docx-read-projections.cjs'); const inv = require('../../src/adapters/docx/inventory.cjs');
  assert.equal(rt.XLSX_PROJECTIONS, xr.XLSX_PROJECTIONS); assert.equal(rt.readRange, xr.readRange); assert.equal(rt.xlsxRequest, xr.xlsxRequest);
  assert.equal(rt.DOCX_PROJECTIONS, dp.DOCX_PROJECTIONS); assert.equal(rt.cellFormatProjection, dp.cellFormatProjection); assert.equal(rt.tocSummaryOf, dp.tocSummaryOf);
  assert.equal(rt.trackChangesContextOf, inv.trackChangesContextOf); assert.equal(rt.derivedChangeIdentifier, inv.derivedChangeIdentifier);
  assert.ok(Object.isFrozen(rt.FORMATS) && Object.isFrozen(rt.OPERATIONS) && Object.isFrozen(rt.OPERATIONS.xlsx) && Object.isFrozen(rt.OPERATIONS.docx));
  assert.deepEqual(Object.keys(rt.FORMATS), ['xlsx', 'docx']); assert.deepEqual(Object.keys(rt.OPERATIONS), ['xlsx', 'docx']);
  assert.equal(rt.FORMATS.docx, rt.FORMATS.docx); assert.equal(rt.FORMATS.xlsx, rt.FORMATS.xlsx);
  assert.equal(rt.FORMATS.docx, require('../../src/server/docx-read.cjs').FORMAT); assert.equal(rt.FORMATS.xlsx, xr.FORMAT);
  assert.equal(rt.FORMATS.pptx, undefined); assert.equal(rt.OPERATIONS.pptx, undefined);
});
