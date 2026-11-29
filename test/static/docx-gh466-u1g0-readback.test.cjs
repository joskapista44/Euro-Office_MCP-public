'use strict';
// R3b U8: createDocxWriteExecution (and its statement order) lives in docx-write-execution.cjs

/**
 * GH #466 U1-G0 (offline): the additive per-operation `readback` / `readbackSource` of docx_execute_task.
 * live-verify: lifted from the family's OWN L1 evidence (shapes / images / table dimensions / page setup / format_text); stored-package: the saved-package verifies of
 * set_page_setup type / distance / startPageNumber overlay the live value of the same field. NEGATIVE: no extractor / SATISFIED / L1 not passed / evidence without the
 * field -> `none` + a named reason, NEVER a value derived from the request.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const R = require('../../src/server/docx-readback.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const FX = path.join(__dirname, '..', 'fixtures', 'gh424-u1b');
const realDoc = k => fs.readFileSync(path.join(FX, k, 'part-word__document.xml'), 'utf8');
const pkg = documentXml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': documentXml });
const stripRestart = xml => xml.replace(/<w:pgNumType\b[^>]*\/?>/g, '');

// receipt / final fixtures in the exact shape mapExecutionResult / the executor produce (l1 = { verdict, evidence: { ok, evidence: <family>, operationId } })
const l1 = (id, fam, verdict = 'PASS') => ({ layer: 'PRIMITIVE', verdict, evidence: { ok: verdict === 'PASS', evidence: fam, operationId: id } });
const receipt = (...ops) => ({ ok: true, operations: ops.map(o => ({ verification: null, l1: 'PASS', l3: 'PASS', ...o })), persistence: { state: 'FORCESAVE_CONFIRMED' } });
const run = (steps, ops, l1s) => R.applyReadback(receipt(...ops), { execution: { primitiveVerification: l1s } }, { task: { steps } });
const one = (step, fam, status = 'APPLIED', verdict = 'PASS') => run([step], [{ id: 's0', status }], [l1('s0', fam, verdict)]).operations[0];

test('resize_shape / set_image_size: the stored EMU size the L1 read, live-verify', () => {
  const a = one({ intent: 'resize_shape' }, { anchor: 'x', widthEmu: 1800000, heightEmu: 900000 });
  assert.deepEqual([a.readback, a.readbackSource], [{ widthEmu: 1800000, heightEmu: 900000 }, 'live-verify']); assert.equal(a.readbackReason, undefined);
  const b = one({ intent: 'set_image_size' }, { index: 0, widthEmu: 7, heightEmu: 9 });
  assert.deepEqual(b.readback, { widthEmu: 7, heightEmu: 9 });
});

test('set_shape_position / set_image_position: the six placement fields as read (the value, not the request)', () => {
  const fam = { anchor: 'x', drawingType: 'anchor', hRel: 'page', hAlign: undefined, hOffset: 100, vRel: 'paragraph', vAlign: 'top', vOffset: 5 };
  assert.equal(one({ intent: 'set_shape_position' }, fam).readbackSource, 'none', 'a missing hAlign (undefined) is NOT filled in');
  const full = { ...fam, hAlign: 'left' };
  assert.deepEqual(one({ intent: 'set_shape_position' }, full).readback, { hRel: 'page', hAlign: 'left', hOffset: 100, vRel: 'paragraph', vAlign: 'top', vOffset: 5 });
  assert.deepEqual(one({ intent: 'set_image_position' }, { index: 0, ...full }).readback, { hRel: 'page', hAlign: 'left', hOffset: 100, vRel: 'paragraph', vAlign: 'top', vOffset: 5 });
});

test('set_textbox_layout: the four insets and the body anchor', () => {
  assert.deepEqual(one({ intent: 'set_textbox_layout' }, { anchor: 'x', lIns: 1, tIns: 2, rIns: 3, bIns: 4, bodyAnchor: 'ctr' }).readback, { lIns: 1, tIns: 2, rIns: 3, bIns: 4, bodyAnchor: 'ctr' });
});

test('set_table_dimensions: ONLY the requested axes, from dimensionsAfter', () => {
  const dimensionsAfter = { rows: [{ height: { rule: 'atLeast', value: 300 }, cells: [{ width: { type: 'dxa', w: 1000 } }, { width: { type: 'dxa', w: 2000 } }] }, { height: { rule: 'exact', value: 500 }, cells: [{ width: { type: 'dxa', w: 1000 } }, { width: { type: 'dxa', w: 2000 } }] }], grid: [1000, 2000], layout: 'fixed' };
  const h = one({ intent: 'set_table_dimensions' }, { table: 0, fields: { rowHeights: [{ row: 1, rule: 'exact', height: 500 }] }, dimensionsAfter });
  assert.deepEqual(h.readback, { rowHeights: [{ row: 1, height: { rule: 'exact', value: 500 } }] }); assert.equal(h.readbackSource, 'live-verify');
  const w = one({ intent: 'set_table_dimensions' }, { table: 0, fields: { columnWidths: [1000, 2000], layout: 'fixed' }, dimensionsAfter });
  assert.deepEqual(Object.keys(w.readback), ['columnWidths', 'grid', 'layout']); assert.deepEqual(w.readback.grid, [1000, 2000]); assert.equal(w.readback.columnWidths[1][1].w, 2000);
  assert.equal(one({ intent: 'set_table_dimensions' }, { table: 0, fields: { rowHeights: [{ row: 9, rule: 'exact', height: 5 }] }, dimensionsAfter }).readbackSource, 'none', 'a row the read does not hold is not invented');
});

test('set_page_setup (live fields): size / margins / columns read off sectionReadAfter; a field the read lacks -> none', () => {
  const sec = { pageWidth: 11906, pageHeight: 16838, margins: { left: 1, top: 2, right: 3, bottom: 4 }, columnsCount: 2, columnsSpaces: [720], headerDistance: 708, startPageNumber: 3, type: 'nextPage' };
  const a = one({ intent: 'set_page_setup' }, { section: 0, fields: { size: { width: 11906, height: 16838 }, margins: { left: 1, top: 2, right: 3, bottom: 4 }, columns: { count: 2, space: 720 } }, sectionReadAfter: sec });
  assert.deepEqual(a.readback, { size: { width: 11906, height: 16838 }, margins: { left: 1, top: 2, right: 3, bottom: 4 }, columns: { count: 2, spaces: [720] } }); assert.equal(a.readbackSource, 'live-verify');
  assert.equal(one({ intent: 'set_page_setup' }, { section: 0, fields: { footerDistance: 500 }, sectionReadAfter: sec }).readbackSource, 'none');
});

test('format_text: the observed value of the requested format keys only', () => {
  const a = one({ intent: 'format_text' }, { text: 't', format: { bold: true, spacing: 20 }, observed: { bold: true, spacing: 20, italic: false }, missing: [], unobservable: [] });
  assert.deepEqual(a.readback, { bold: true, spacing: 20 });
});

// ---- NEGATIVE: never a made-up value ----------------------------------------------------------------------------------------------------------------------------------------------

test('NEG: an intent with no extractor, a SATISFIED step, a non-passing L1 and evidence without the field are `none` + a named reason, readback null', () => {
  const x = one({ intent: 'insert_paragraph_after' }, { text: 'x' }); assert.deepEqual([x.readback, x.readbackSource, x.readbackReason], [null, 'none', 'no-readback-extractor:insert_paragraph_after']);
  const s = run([{ intent: 'resize_shape' }], [{ id: 's0', status: 'SATISFIED' }], []).operations[0]; assert.deepEqual([s.readback, s.readbackSource, s.readbackReason], [null, 'none', 'satisfied-before-dispatch:no-post-write-read']);
  const f = one({ intent: 'resize_shape' }, { widthEmu: 1, heightEmu: 2 }, 'APPLIED', 'FAIL'); assert.deepEqual([f.readback, f.readbackSource, f.readbackReason], [null, 'none', 'l1-verification-not-passed']);
  const m = one({ intent: 'resize_shape' }, { widthEmu: 1 }); assert.deepEqual([m.readback, m.readbackSource, m.readbackReason], [null, 'none', 'l1-evidence-lacks-the-requested-field']);
  const noL1 = run([{ intent: 'resize_shape' }], [{ id: 's0', status: 'APPLIED' }], []).operations[0]; assert.equal(noL1.readbackReason, 'l1-verification-not-passed');
});

test('ADDITIVE: every pre-existing operation field is unchanged, a receipt without operations is returned as is, the step id (not the index) is matched', () => {
  const r = run([{ intent: 'resize_shape', id: 'big' }], [{ id: 'big', status: 'APPLIED' }], [l1('big', { widthEmu: 1, heightEmu: 2 })]);
  const { readback, readbackSource, ...rest } = r.operations[0]; assert.deepEqual(rest, { id: 'big', status: 'APPLIED', verification: null, l1: 'PASS', l3: 'PASS' });
  const two = run([{ intent: 'insert_paragraph_after' }, { intent: 'resize_shape', id: 'big' }], [{ id: 'big', status: 'APPLIED' }], [l1('big', { widthEmu: 1, heightEmu: 2 })]).operations[0];
  assert.deepEqual(two.readback, { widthEmu: 1, heightEmu: 2 }, 'the operation is matched to its step by id (`step.id || s<index>`), never by its position in the receipt');
  const fail = { ok: false, stage: 'OPEN' }; assert.equal(R.applyReadback(fail, {}, { task: { steps: [] } }), fail);
});

// ---- stored-package ---------------------------------------------------------------------------------------------------------------------------------------------------------------

const step = { intent: 'set_page_setup', section: { index: 1, of: 2 }, startPageNumber: 1 };
const opId = ps.plan(step, 0).operation.id;
const v = { fileId: '7', task: { steps: [step] } };
const okReceipt = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
const final = { execution: { appliedOperations: [{ operationId: opId, status: 'APPLIED' }] } };
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const AFTER = realDoc('pn_restart'); const BEFORE = stripRestart(AFTER);

test('stored startPageNumber: the value in the SAVED package replaces the live one (stored-package); a package without it reads null, not the request', async () => {
  const live = { section: 1, fields: { startPageNumber: 1, size: { width: 11906, height: 16838 } }, sectionReadAfter: { pageWidth: 11906, pageHeight: 16838, startPageNumber: 1 } };
  const base = R.applyReadback(receipt({ id: opId, status: 'APPLIED' }), { execution: { primitiveVerification: [l1(opId, live)] } }, v);
  assert.deepEqual(base.operations[0].readback, { size: { width: 11906, height: 16838 }, startPageNumber: 1 });
  const pv = await D.runSectionStartStoredVerify({ corePropertiesSource: source(pkg(AFTER)), v, r: okReceipt, final, prePackageBytes: pkg(BEFORE) });
  assert.deepEqual(pv.stored, { startPageNumber: 1 });
  const r = R.applyStoredReadback(D.applySectionStartStoredVerify(base, pv)); const o = r.operations[0];
  assert.deepEqual(o.readback, { size: { width: 11906, height: 16838 }, startPageNumber: 1 }); assert.equal(o.readbackSource, 'mixed'); assert.deepEqual(o.readbackFieldSources, { size: 'live-verify', startPageNumber: 'stored-package' });
  const miss = await D.runSectionStartStoredVerify({ corePropertiesSource: source(pkg(BEFORE)), v, r: okReceipt, final, prePackageBytes: pkg(BEFORE) });
  assert.deepEqual(miss.stored, { startPageNumber: null }); assert.equal(miss.status, 'MISMATCH');
  const m = R.applyStoredReadback(D.applySectionStartStoredVerify(base, miss)).operations[0]; assert.equal(m.readback.startPageNumber, null);
});

test('stored-only operation: readbackSource is `stored-package` (uniform), no field-source map, the none-reason is dropped', () => {
  const rc = { ok: true, operations: [{ id: 'a', status: 'APPLIED', readback: null, readbackSource: 'none', readbackReason: 'l1-verification-not-passed' }], persistence: { sectionDistanceStored: { checked: ['a'], stored: { headerDistance: 708 } } } };
  const o = R.applyStoredReadback(rc).operations[0];
  assert.deepEqual([o.readback, o.readbackSource, 'readbackReason' in o, 'readbackFieldSources' in o], [{ headerDistance: 708 }, 'stored-package', false, false]);
  const other = R.applyStoredReadback({ ...rc, operations: [{ ...rc.operations[0], id: 'b' }] }).operations[0]; assert.equal(other.readbackSource, 'none', 'an operation the stored verify did not check keeps its own readback');
});

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

test('END-TO-END (the real executor + docx_execute_task wiring, fake transport): every operation of a real receipt carries readbackSource -- an intent without an extractor is `none` + a named reason, never a value', async () => {
  const paragraphs = [{ text: 'Heading', level: 1, props: { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'en-US' } }, { text: 'A paragraph.', props: { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'en-US' } }];
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs'); const { htmlOf } = require('../fakes/fake-docx-driver.cjs');
  const b = normalizeInventory({ html: htmlOf(paragraphs), paragraphs }).blocks.find(x => x.text === 'A paragraph.');
  const store = createStore(paragraphs);
  const execute = D.createDocxWriteExecution({ configSource: { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'K' } }; } }, gate: require('../../src/server/session-gate.cjs').createSessionGate(), runtime: { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) }, createDriver: () => createFakeDocxDriver(store, { saveObserver: true, documentKey: () => 'K' }) });
  const r = await execute({ fileId: '1', task: { id: 't', steps: [{ intent: 'rewrite_paragraph', selector: { text: 'A paragraph.', kind: b.kind, before: b.locator.context.before, after: b.locator.context.after }, text: 'B paragraph.' }] } });
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 400)); assert.equal(r.operations.length, 1);
  assert.deepEqual([r.operations[0].readback, r.operations[0].readbackSource, r.operations[0].readbackReason], [null, 'none', 'no-readback-extractor:rewrite_paragraph']);
});

test('WIRING GUARD (structural): applyReadback runs right after mapExecutionResult, applyStoredReadback after the three section stored verifies and before the z-order one', () => {
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-write-execution.cjs'), 'utf8');
  const at = t => { const i = src.indexOf(t); assert.notEqual(i, -1, t); return i; };
  assert.ok(at("r = applyReadback(r, final, v);") > at("r = mapExecutionResult(final, v, 'docx_execute_task');"));
  const stored = at('r = applyStoredReadback(r);');
  for (const t of ['r = applySectionTypeStoredVerify(', 'r = applySectionDistanceStoredVerify(', 'r = applySectionStartStoredVerify(']) assert.ok(stored > at(t), t);
  assert.ok(stored < at('r = applyZOrderStoredVerify('));
});

test('stored distance / type: the run functions carry the stored value of the addressed section (a package whose pgMar header differs reads that value, not the request)', async () => {
  const { storedSectionDistances } = require('../../src/adapters/docx/section-distance-xml.cjs');
  const dist = storedSectionDistances(AFTER).sections; assert.equal(dist.length, 2);
  const actual = dist[1].headerDistance; assert.equal(typeof actual, 'number');
  const dstep = { intent: 'set_page_setup', section: { index: 1, of: 2 }, headerDistance: actual + 100 };
  const dop = ps.plan(dstep, 0).operation;
  const dv = { fileId: '7', task: { steps: [dstep] } }; const dfinal = { execution: { appliedOperations: [{ operationId: dop.id, status: 'APPLIED' }] } };
  const pv = await D.runSectionDistanceStoredVerify({ corePropertiesSource: source(pkg(AFTER)), v: dv, r: okReceipt, final: dfinal, prePackageBytes: pkg(AFTER) });
  assert.equal(pv.status, 'MISMATCH'); assert.deepEqual(pv.stored, { headerDistance: actual });
  const o = R.applyStoredReadback(D.applySectionDistanceStoredVerify({ ...okReceipt, operations: [{ id: dop.id, status: 'APPLIED', readback: null, readbackSource: 'none', readbackReason: 'x' }] }, pv)).operations[0];
  assert.deepEqual([o.readback, o.readbackSource], [{ headerDistance: actual }, 'stored-package']);
  assert.ok(Object.keys(D).includes('runSectionTypeStoredVerify'));
});
