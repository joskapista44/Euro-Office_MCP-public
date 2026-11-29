'use strict';

/**
 * GH #464 U1c-b (internal tracker): set_page_setup `headerDistance` / `footerDistance` -- the page-edge distance (twips) of the header / footer of THE ADDRESSED section -- through the TARGET path on the fake transport (the docx-w11-page-setup.test.cjs shape), plus the STORED reader
 * (section-distance-xml.cjs, read on the REAL capture packages of the GH #464 U0b run), the STORED verify and the schema. The LIVE facts the model follows (GH #464 U1c-a, prod DS): ApiSection.Set/GetHeaderDistance + Set/GetFooterDistance exist, take TWIPS, change only the
 * addressed section's own field -- and the engine VALIDATES NOTHING (0 / -10 / 100000 were all stored), so every refusal below is the PRODUCT's.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const { storedSectionDistances } = require('../../src/adapters/docx/section-distance-xml.cjs');
const { DOCX_STEP_SCHEMAS_ALL } = require('../../src/server/docx-write-tools.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

const store = sections => createStore([{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }], { doc: { sections } });
async function run(s, task, script = {}) {
  let t = 0; const driver = createFakeDocxDriver(s, script);
  const result = await withSession({ driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } }, docxAdapter, createExecutor(task));
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'u1cb', steps });
const sps = (fields, index = 0, of = 1) => ({ intent: 'set_page_setup', section: { index, of }, ...fields });
const status = (x, i = 0) => x.appliedOperations[i].status;
const reason = (x, i = 0) => { const e = x.appliedOperations[i].evidence; return (e && e.evidence && e.evidence.reason) || (e && e.reason); };
const sec = (h, f, extra = {}) => ({ headerDistance: h, footerDistance: f, ...extra });

// ---- the write, the retry, the attribution ------------------------------------------------------------------------------------------------------------------------------------------------

test('headerDistance: the write lands on the addressed section, a RETRY is SATISFIED with 0 writes / 0 commands, the footer distance, the margins and the size are unchanged', async () => {
  const s = store([sec(720, 720)]);
  const first = await run(s, task(sps({ headerDistance: 1080 }))); assert.equal(first.result.editOk, true, JSON.stringify(first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(status(first.x), OPERATION_STATUS.APPLIED); assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS')); assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
  const d = s.durableDoc.sections[0]; assert.deepEqual([d.headerDistance, d.footerDistance, d.margins, d.pageWidth, d.pageHeight], [1080, 720, { top: 1440, right: 1440, bottom: 1440, left: 1440 }, 12240, 15840]);
  const second = await run(s, task(sps({ headerDistance: 1080 }))); assert.equal(status(second.x), OPERATION_STATUS.SATISFIED); assert.deepEqual([second.m.writes, second.m.commands], [0, 0]);
});

test('footerDistance twin, and BOTH in one step; 0 is a VALID distance (stored and read back as the number 0, not confused with a gap)', async () => {
  const s = store([sec(720, 720)]);
  assert.equal((await run(s, task(sps({ footerDistance: 0 })))).result.editOk, true); assert.deepEqual([s.durableDoc.sections[0].headerDistance, s.durableDoc.sections[0].footerDistance], [720, 0]);
  assert.equal((await run(s, task(sps({ headerDistance: 360, footerDistance: 1080 })))).result.editOk, true); assert.deepEqual([s.durableDoc.sections[0].headerDistance, s.durableDoc.sections[0].footerDistance], [360, 1080]);
});

test('ATTRIBUTION control: a write on section 1 leaves section 0 untouched (and the other way round)', async () => {
  const s = store([sec(720, 720), sec(360, 360)]);
  assert.equal((await run(s, task(sps({ headerDistance: 1080 }, 1, 2)))).result.editOk, true);
  assert.deepEqual(s.durableDoc.sections.map(x => [x.headerDistance, x.footerDistance]), [[720, 720], [1080, 360]]);
  assert.equal((await run(s, task(sps({ footerDistance: 540 }, 0, 2)))).result.editOk, true);
  assert.deepEqual(s.durableDoc.sections.map(x => [x.headerDistance, x.footerDistance]), [[720, 540], [1080, 360]]);
});

// ---- the refusals (the engine validates nothing: these are the product's) -------------------------------------------------------------------------------------------------------------------

test('plan(): a negative, fractional, string, null, NaN or infinite distance is refused BY NAME; 0 and a positive integer pass; the unknown-field guard still holds; "at least one field" names the new fields', () => {
  const ok = v => ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, headerDistance: v }, 0);
  for (const bad of [-1, -10, 1.5, '720', null, NaN, Infinity, true]) { const r = ok(bad); assert.equal(r.ok, false, String(bad)); assert.match(r.detail, /headerDistance must be a non-negative integer \(twips; 0 is valid\)/); }
  assert.equal(ok(0).ok, true); assert.equal(ok(1080).ok, true); assert.deepEqual(ok(1080).operation.fields, { headerDistance: 1080 });
  const f = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, footerDistance: -5 }, 0); assert.match(f.detail, /footerDistance must be a non-negative integer/);
  assert.match(ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, headerDistances: 5 }, 0).detail, /field-unsupported/);
  assert.match(ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 } }, 0).detail, /headerDistance/);
});

test('a distance LARGER than the section\'s page height is a named FAIL_CLOSED before any dispatch (0 dispatches, the file unchanged); EQUAL to the height is allowed; with a `size` in the same step the NEW height counts', async () => {
  const s = store([sec(720, 720)]);
  const far = await run(s, task(sps({ headerDistance: 15841 }))); assert.equal(status(far.x), OPERATION_STATUS.FAILED); assert.equal(reason(far.x), 'FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-headerDistance-exceeds-page-height:15841>15840'); assert.equal(far.driver.calls.dispatch, 0);
  assert.equal(s.durableDoc.sections[0].headerDistance, 720, 'nothing was written');
  const foot = await run(s, task(sps({ footerDistance: 99999 }))); assert.equal(reason(foot.x), 'FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-footerDistance-exceeds-page-height:99999>15840');
  assert.equal((await run(s, task(sps({ headerDistance: 15840 })))).result.editOk, true, 'the page height itself is allowed (not larger than)');
  const withSize = await run(store([sec(720, 720)]), task(sps({ size: { width: 12240, height: 30000 }, headerDistance: 20000 }))); assert.equal(withSize.result.editOk, true, JSON.stringify(withSize.x.appliedOperations.map(e => [e.status, e.evidence])));
});

test('a section whose distance the driver could NOT read is FAIL_CLOSED before dispatch (named field, never a guessed baseline)', async () => {
  const { x, driver } = await run(store([{}]), task(sps({ headerDistance: 1080 })));
  assert.equal(status(x), OPERATION_STATUS.FAILED); assert.equal(reason(x), 'FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-field-unobservable:headerDistance'); assert.equal(driver.calls.dispatch, 0);
});

// ---- the verification catches collateral --------------------------------------------------------------------------------------------------------------------------------------------------

test('FAULT: the setter also moves the SIBLING distance of the same section -> the L3 preservation check FAILS (the requested field alone is not enough)', async () => {
  const { x } = await run(store([sec(720, 720)]), task(sps({ headerDistance: 1080 })), { fault: 'ps-distance-sibling' });
  assert.ok(x.preservationVerification.some(v => v.verdict === 'FAIL'), JSON.stringify(x.preservationVerification));
});
test('FAULT: the write moves ANOTHER section\'s distance -> the L3 preservation check FAILS', async () => {
  const { x } = await run(store([sec(720, 720), sec(360, 360)]), task(sps({ footerDistance: 900 }, 0, 2)), { fault: 'ps-distance-other-section' });
  assert.ok(x.preservationVerification.some(v => v.verdict === 'FAIL'), JSON.stringify(x.preservationVerification));
});

// ---- the stored reader and the stored verify -------------------------------------------------------------------------------------------------------------------------------------------------

const FX = path.join(__dirname, '..', 'fixtures', 'gh464-header-footer');
const docXml = k => fs.readFileSync(path.join(FX, k, 'part-word__document.xml'), 'utf8');

test('the STORED reader on the REAL capture packages: hf_default 720 / 720, hf_distance 360 / 360, hf_pdf_reference 1080 / 720, hf_two_sections 720 / 720 on BOTH sections (document order = section order)', () => {
  assert.deepEqual(storedSectionDistances(docXml('hf_default')).sections, [{ headerDistance: 720, footerDistance: 720 }]);
  assert.deepEqual(storedSectionDistances(docXml('hf_distance')).sections, [{ headerDistance: 360, footerDistance: 360 }]);
  assert.deepEqual(storedSectionDistances(docXml('hf_pdf_reference')).sections, [{ headerDistance: 1080, footerDistance: 720 }]);
  assert.deepEqual(storedSectionDistances(docXml('hf_two_sections')).sections, [{ headerDistance: 720, footerDistance: 720 }, { headerDistance: 720, footerDistance: 720 }]);
});
test('the STORED reader: an ABSENT attribute is null (not stated -- never a default), no <w:pgMar> at all is null / null, a tracked sectPrChange is cut out (not a section), an unreadable part is a named gap', () => {
  const w = body => `<w:document><w:body>${body}</w:body></w:document>`;
  assert.deepEqual(storedSectionDistances(w('<w:sectPr><w:pgMar w:top="1440" w:header="360"/></w:sectPr>')).sections, [{ headerDistance: 360, footerDistance: null }]);
  assert.deepEqual(storedSectionDistances(w('<w:sectPr><w:pgSz w:w="1" w:h="2"/></w:sectPr>')).sections, [{ headerDistance: null, footerDistance: null }]);
  // a tracked change holds the OLD properties in a nested sectPr: the reader must not take them (outer WITHOUT its own pgMar, nested WITH one -> null / null, not 9 / 9)
  assert.deepEqual(storedSectionDistances(w('<w:sectPr><w:pgSz w:w="1" w:h="2"/><w:sectPrChange w:id="1"><w:sectPr><w:pgMar w:header="9" w:footer="9"/></w:sectPr></w:sectPrChange></w:sectPr>')).sections, [{ headerDistance: null, footerDistance: null }]);
  assert.equal(storedSectionDistances(w('<w:sectPr><w:pgMar w:header="360" w:footer="360"/><w:sectPrChange w:id="1"><w:sectPr><w:pgMar w:header="9" w:footer="9"/></w:sectPr></w:sectPrChange></w:sectPr>')).sections.length, 1);
  assert.deepEqual(storedSectionDistances(''), { sections: null, reason: 'document-xml-unreadable' }); assert.deepEqual(storedSectionDistances(null), { sections: null, reason: 'document-xml-unreadable' });
});

test('storedSectionDistanceVerify: VERIFIED when only the requested field of the requested section moved; MISMATCH names a missing write, a moved sibling, a moved other section, a changed count; NOT_MEASURED for an unreadable / mis-sized baseline', () => {
  const op = { sectionIndex: 0, sectionCount: 2, fields: { headerDistance: 1080 } }; const B = [{ headerDistance: 720, footerDistance: 720 }, { headerDistance: 360, footerDistance: 360 }];
  const mod = (i, f, v) => B.map((x, j) => (j === i ? { ...x, [f]: v } : x));
  assert.equal(ps.storedSectionDistanceVerify(op, B, mod(0, 'headerDistance', 1080)).status, 'VERIFIED');
  assert.deepEqual(ps.storedSectionDistanceVerify(op, B, B).mismatches.map(m => m.part), ['section[0].headerDistance']);
  assert.deepEqual(ps.storedSectionDistanceVerify(op, B, mod(0, 'footerDistance', 5).map((x, i) => (i === 0 ? { ...x, headerDistance: 1080 } : x))).mismatches.map(m => m.part), ['section[0].footerDistance (must not change)']);
  assert.deepEqual(ps.storedSectionDistanceVerify(op, B, mod(0, 'headerDistance', 1080).map((x, i) => (i === 1 ? { ...x, headerDistance: 1 } : x))).mismatches.map(m => m.part), ['section[1].headerDistance (must not change)']);
  assert.equal(ps.storedSectionDistanceVerify(op, B, [B[0]]).mismatches[0].part, 'section-count');
  assert.equal(ps.storedSectionDistanceVerify(op, null, B).status, 'NOT_MEASURED'); assert.match(ps.storedSectionDistanceVerify(op, [B[0]], B).failureReason, /stored-section-count-before-differs/);
  assert.equal(ps.storedSectionDistanceVerify({ ...op, fields: { startPageNumber: 3 } }, B, B).status, 'NOT_MEASURED');
});

// ---- the schema ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('the set_page_setup step schema carries both fields as non-negative integers, still rejects unknown properties, and still requires intent + section', () => {
  const s = DOCX_STEP_SCHEMAS_ALL.set_page_setup;
  for (const f of ['headerDistance', 'footerDistance']) assert.deepEqual([s.properties[f].type, s.properties[f].minimum], ['integer', 0]);
  assert.equal(s.additionalProperties, false); assert.deepEqual([...s.required], ['intent', 'section']);
});

// ---- read_page_setup: the per-section distances from the STORED package -----------------------------------------------------------------------------------------------------------------

const { createReadTool } = require('../../src/server/read-tools.cjs');
const { fakeBroker, FILE } = require('../fakes/read-editors.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const sectXml = (h, f) => `<w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" ${h === null ? '' : `w:header="${h}" `}${f === null ? '' : `w:footer="${f}" `}w:gutter="0"/></w:sectPr>`;
const docOf = (...sects) => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${sects.slice(0, -1).map(s => `<w:p><w:pPr>${s}</w:pPr></w:p>`).join('')}<w:p><w:r><w:t>x</w:t></w:r></w:p>${sects[sects.length - 1]}</w:body></w:document>`;
const pkgOf = xml => ({ ok: true, bytes: writeZipEntries(new Map([['word/document.xml', Buffer.from(xml)]])) });
const readTool = (sections, corePropertiesSource) => { const s = createStore([{ text: 'Body', props: { ...PLAIN } }], { doc: { sections } }); return createReadTool('docx', { configSource: fakeBroker('docx').source, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(s, {}), corePropertiesSource }); };
const SEC = { pageWidth: 12240, pageHeight: 15840, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }, columnsCount: 1, columnsSpaces: [], startPageNumber: 1 };

test('read_page_setup: per section headerDistance / footerDistance from the STORED <w:pgMar> (document order = section order): a number, and null where the package states none (never a guessed default)', async () => {
  const src = { readPackage: async () => pkgOf(docOf(sectXml(720, 720), sectXml(360, null))) };
  const r = await readTool([{ ...SEC }, { ...SEC }], src).handler({ fileId: FILE, operation: 'read_page_setup' }); assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.result.sections.map(s => [s.headerDistance, s.footerDistance]), [[720, 720], [360, null]]);
});
test('read_page_setup: no package source / an unreadable package / a stored section count that does not line up with the live one -> a NAMED gap on both fields, the section read is NOT refused', async () => {
  const none = await readTool([{ ...SEC }], null).handler({ fileId: FILE, operation: 'read_page_setup' }); assert.equal(none.ok, true);
  assert.match(none.result.sections[0].headerDistance, /^UNOBSERVABLE:section-distances-stored-read-unavailable: no broker package source/); assert.equal(none.result.sections[0].footerDistance, none.result.sections[0].headerDistance);
  const denied = await readTool([{ ...SEC }], { readPackage: async () => ({ ok: false, detail: 'broker ACCESS_DENIED' }) }).handler({ fileId: FILE, operation: 'read_page_setup' }); assert.match(denied.result.sections[0].headerDistance, /stored-read-unavailable: broker ACCESS_DENIED/);
  const skew = await readTool([{ ...SEC }, { ...SEC }], { readPackage: async () => pkgOf(docOf(sectXml(720, 720))) }).handler({ fileId: FILE, operation: 'read_page_setup' }); assert.match(skew.result.sections[0].headerDistance, /stored-count-differs: stored 1, live 2/);
});

test('the lowered command body calls ONLY the requested setters with the requested twips on the addressed section (the body is executed against a recording Api -- the fake driver reads the meta, not the text)', () => {
  const vm = require('node:vm'); const calls = [];
  const mk = i => ({ SetHeaderDistance: v => calls.push([i, 'H', v]), SetFooterDistance: v => calls.push([i, 'F', v]), SetPageSize: () => calls.push([i, 'size']), SetPageMargins: () => calls.push([i, 'margins']) });
  const secs = [mk(0), mk(1)]; const Api = { GetDocument: () => ({ GetSections: () => secs }) };
  const op = (fields, index) => ps.plan({ intent: 'set_page_setup', section: { index, of: 2 }, ...fields }, 0).operation;
  const lowered = o => ps.lower(o, { kind: 'section_page_setup', sectionIndex: o.sectionIndex, sectionCount: o.sectionCount, fields: o.fields }).body;
  vm.runInNewContext(`(function(){${lowered(op({ headerDistance: 1080 }, 1))}})()`, { Api }); assert.deepEqual(calls.splice(0), [[1, 'H', 1080]]);
  vm.runInNewContext(`(function(){${lowered(op({ footerDistance: 0, headerDistance: 360 }, 0))}})()`, { Api }); assert.deepEqual(calls.splice(0), [[0, 'H', 360], [0, 'F', 0]]);
  vm.runInNewContext(`(function(){${lowered(op({ footerDistance: 5 }, 0))}})()`, { Api: { GetDocument: () => ({ GetSections: () => [mk(0)] }) } }); assert.deepEqual(calls.splice(0), [], 'a section-count mismatch dispatches nothing');
});
