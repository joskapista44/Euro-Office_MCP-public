'use strict';
// R3b U8: createDocxWriteExecution (and its statement order) lives in docx-write-execution.cjs

/**
 * GH #466 U1-G1 (offline): set_page_setup `size` also takes an ARBITRARY { widthTwips, heightTwips } (portrait OR landscape) beside the two preset { width, height } pairs. LIVE-measured premises (the U1-G1 technique
 * probe): SetPageSize stores w / h exactly, the engine derives w:orient from the ratio, the 3rd argument is inert in the stored values, margins and other sections stay -- so there is NO orientation field, and the
 * SAVED package is re-judged BY VALUE (the engine re-serialises the sectPr bytes of a real write): the addressed section's w / h / derived orient, margins, every other section.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const X = require('../../src/adapters/docx/section-size-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const MAR = '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const sect = (sz, mar = MAR) => `<w:sectPr>${sz}${mar}</w:sectPr>`;
const docOf = (sz0, sz1, m0 = MAR, m1 = MAR) => `<w:document><w:body><w:p><w:pPr>${sect(sz0, m0)}</w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>${sect(sz1, m1)}</w:body></w:document>`;
const P0 = '<w:pgSz w:w="12240" w:h="15840"/>'; const L1 = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>';
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const step = (size, extra = {}) => ({ intent: 'set_page_setup', section: { index: 0, of: 2 }, size, ...extra });
const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });

// ---- plan ----------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('plan: the preset form is unchanged (no `form` key); the arbitrary form is portrait OR landscape and carries form:twips; a mix, a square, an out-of-range value and the preset landscape are named refusals', () => {
  assert.deepEqual(ps.plan(step({ width: 12240, height: 15840 }), 0).operation.fields.size, { width: 12240, height: 15840 });
  assert.deepEqual(ps.plan(step({ widthTwips: 11000, heightTwips: 15000 }), 0).operation.fields.size, { width: 11000, height: 15000, form: 'twips' });
  assert.deepEqual(ps.plan(step({ widthTwips: 15000, heightTwips: 11000 }), 0).operation.fields.size, { width: 15000, height: 11000, form: 'twips' }, 'landscape is measured in this form');
  for (const [size, re] of [[{ width: 1, widthTwips: 1 }, /EITHER .* OR .* not a mix/], [{ width: 12240, heightTwips: 15840 }, /EITHER .* OR .* not a mix/], [{ widthTwips: 11000, heightTwips: 11000 }, /square page/],
    [{ widthTwips: 1439, heightTwips: 15000 }, /1440\.\.31680/], [{ widthTwips: 15000, heightTwips: 31681 }, /1440\.\.31680/], [{ widthTwips: 1440.5, heightTwips: 15000 }, /1440\.\.31680/], [{ width: 15840, height: 12240 }, /only available as \{ widthTwips, heightTwips \}/],
    [{ widthTwips: 11000 }, /exactly/], [{ widthTwips: 11000, heightTwips: 15000, orientation: 'landscape' }, /exactly/], [{ widthTwips: '11000', heightTwips: 15000 }, /1440\.\.31680/]]) {
    const r = ps.plan(step(size), 0); assert.equal(r.ok, false, JSON.stringify(size)); assert.match(r.detail, re, JSON.stringify(size));
  }
});

// ---- the request schema (before dispatch) ------------------------------------------------------------------------------------------------------------------------------------

test('schema: the two preset pairs and the arbitrary form validate; a mix / an `orientation` field / out-of-range are refused BEFORE dispatch (PRE_DISPATCH, dispatched:false)', () => {
  for (const size of [{ width: 12240, height: 15840 }, { width: 11906, height: 16838 }, { widthTwips: 11000, heightTwips: 15000 }, { widthTwips: 15000, heightTwips: 11000 }]) assert.equal(check(step(size)).ok, true, JSON.stringify(size));
  for (const size of [{ width: 12240, height: 15840, widthTwips: 11000, heightTwips: 15000 }, { widthTwips: 11000, heightTwips: 15000, orientation: 'landscape' }, { widthTwips: 100, heightTwips: 15000 }, { widthTwips: 11000, heightTwips: 40000 }, { width: 12000, height: 15000 }]) {
    const r = check(step(size)); assert.equal(r.ok, false, JSON.stringify(size)); assert.equal(r.stage, 'PRE_DISPATCH'); assert.equal(r.dispatched, false);
  }
  assert.equal(Object.keys(D.DOCX_STEP_SCHEMAS.set_page_setup.properties).includes('orientation'), false, 'there is NO orientation field: the engine derives it from the ratio');
});

// ---- the stored reader ---------------------------------------------------------------------------------------------------------------------------------------------------------

test('stored reader: POS both sections (w / h / orient / pgMar in document order); NEG: no sectPr, no pgSz, a tracked sectPrChange is cut out, garbage', () => {
  const s = X.storedSectionSizes(docOf(P0, L1)).sections;
  assert.deepEqual(s.map(x => [x.widthTwips, x.heightTwips, x.orientation]), [[12240, 15840, null], [15840, 12240, 'landscape']]);
  assert.deepEqual(s[0].margins, { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 720, footer: 720, gutter: 0 });
  assert.deepEqual(X.storedSectionSizes('<w:document><w:body><w:p/></w:body></w:document>').sections, []);
  assert.deepEqual(X.storedSectionSizes('<w:sectPr><w:cols/></w:sectPr>').sections[0], { widthTwips: null, heightTwips: null, orientation: null, margins: Object.fromEntries(X.MARGIN_ATTRS.map(k => [k, null])) });
  const tracked = '<w:sectPr><w:pgSz w:w="1" w:h="2"/><w:sectPrChange w:id="1"><w:sectPr><w:pgSz w:w="9" w:h="9"/></w:sectPr></w:sectPrChange></w:sectPr>';
  assert.deepEqual(X.storedSectionSizes(tracked).sections.map(x => [x.widthTwips, x.heightTwips]), [[1, 2]], 'the OLD properties of a tracked change are not a section');
  assert.equal(X.storedSectionSizes('').sections, null); assert.equal(X.storedSectionSizes(undefined).reason, 'document-xml-unreadable');
});

// ---- the by-value verify ---------------------------------------------------------------------------------------------------------------------------------------------------------

const op = (size, extra = {}) => ps.plan(step(size, extra), 0).operation;
const secs = (...xs) => X.storedSectionSizes(docOf(...xs)).sections;
const NEWL = '<w:pgSz w:w="15000" w:h="11000" w:orient="landscape"/>'; const NEWP = '<w:pgSz w:w="11000" w:h="15000" w:orient="portrait"/>';

test('verify: VERIFIED when the addressed section holds w / h / the ratio-derived orient and nothing else moved (by VALUE -- a re-serialised but equal sectPr is fine)', () => {
  const before = secs(P0, L1);
  assert.equal(ps.storedSectionSizeVerify(op({ widthTwips: 15000, heightTwips: 11000 }), before, secs(NEWL, L1)).status, 'VERIFIED', 'portrait -> landscape');
  assert.equal(ps.storedSectionSizeVerify(op({ widthTwips: 11000, heightTwips: 15000 }), before, secs(NEWP, L1)).status, 'VERIFIED', 'portrait -> portrait, orient attribute newly stored');
  const reser = `<w:pgSz w:orient="landscape" w:h="12240" w:w="15840"/>`; // the other section re-serialised: attribute order differs, VALUES equal
  assert.equal(ps.storedSectionSizeVerify(op({ widthTwips: 15000, heightTwips: 11000 }), before, secs(NEWL, reser)).status, 'VERIFIED');
});

test('verify: MISMATCH names what is wrong -- w, h, orient (a landscape ratio stored without / with the wrong orient), a moved margin, another section, the section count; NOT_MEASURED when unreadable / the count premise is off / not an arbitrary-size request', () => {
  const before = secs(P0, L1); const o = op({ widthTwips: 15000, heightTwips: 11000 });
  const parts = r => r.mismatches.map(m => m.part);
  assert.deepEqual(parts(ps.storedSectionSizeVerify(o, before, secs(P0, L1))).sort(), ['section[0].heightTwips', 'section[0].orientation', 'section[0].widthTwips'].sort(), 'NEG: nothing stored');
  assert.deepEqual(parts(ps.storedSectionSizeVerify(o, before, secs('<w:pgSz w:w="15000" w:h="11000"/>', L1))), ['section[0].orientation'], 'NEG: the right size with NO w:orient');
  assert.deepEqual(parts(ps.storedSectionSizeVerify(o, before, secs('<w:pgSz w:w="15000" w:h="11000" w:orient="portrait"/>', L1))), ['section[0].orientation'], 'NEG: the wrong orient for the ratio');
  assert.deepEqual(parts(ps.storedSectionSizeVerify(o, before, secs('<w:pgSz w:w="11000" w:h="15000" w:orient="portrait"/>', L1))).sort(), ['section[0].heightTwips', 'section[0].orientation', 'section[0].widthTwips'].sort(), 'NEG: w and h swapped');
  assert.deepEqual(parts(ps.storedSectionSizeVerify(o, before, docXml(NEWL, L1, MAR.replace('w:left="1440"', 'w:left="1000"')))), ['section[0].margin.left (must not change)']);
  assert.deepEqual(parts(ps.storedSectionSizeVerify(o, before, secs(NEWL, '<w:pgSz w:w="12240" w:h="15840"/>'))).sort(), ['section[1].heightTwips (must not change)', 'section[1].orientation (must not change)', 'section[1].widthTwips (must not change)']);
  assert.equal(ps.storedSectionSizeVerify(o, before, secs(NEWL, L1).slice(0, 1)).mismatches[0].part, 'section-count');
  assert.equal(ps.storedSectionSizeVerify(o, null, secs(NEWL, L1)).status, 'NOT_MEASURED');
  assert.match(ps.storedSectionSizeVerify(o, secs(P0, L1).slice(0, 1), secs(NEWL, L1).slice(0, 1)).failureReason, /stored-section-count-before-differs/);
  assert.equal(ps.storedSectionSizeVerify(op({ width: 12240, height: 15840 }), before, secs(P0, L1)).failureReason, 'no-arbitrary-size-request', 'the preset form is not judged here');
});
function docXml(sz0, sz1, m0) { return X.storedSectionSizes(docOf(sz0, sz1, m0)).sections; }

test('verify: a margin / distance the SAME step also asked for is not "must not change"; an unasked one still is', () => {
  const before = secs(P0, L1); const after0 = (m) => X.storedSectionSizes(docOf(NEWL, L1, m)).sections;
  const moved = MAR.replace('w:top="1440"', 'w:top="1001"').replace('w:right="1440"', 'w:right="1203"').replace('w:bottom="1440"', 'w:bottom="1304"').replace('w:left="1440"', 'w:left="1102"');
  const withMargins = op({ widthTwips: 15000, heightTwips: 11000 }, { margins: { top: 1001, right: 1203, bottom: 1304, left: 1102 } });
  assert.equal(ps.storedSectionSizeVerify(withMargins, before, after0(moved)).status, 'VERIFIED', 'asked margins moved');
  assert.equal(ps.storedSectionSizeVerify(op({ widthTwips: 15000, heightTwips: 11000 }), before, after0(moved)).status, 'MISMATCH', 'unasked margins moved');
  const movedHeader = MAR.replace('w:header="720"', 'w:header="500"');
  assert.equal(ps.storedSectionSizeVerify(op({ widthTwips: 15000, heightTwips: 11000 }, { headerDistance: 500 }), before, after0(movedHeader)).status, 'VERIFIED');
  assert.deepEqual(ps.storedSectionSizeVerify(op({ widthTwips: 15000, heightTwips: 11000 }, { headerDistance: 500 }), before, after0(MAR.replace('w:footer="720"', 'w:footer="500"'))).mismatches.map(m => m.part), ['section[0].margin.footer (must not change)']);
});

// ---- the handler functions, the receipt and the readback --------------------------------------------------------------------------------------------------------------------

const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = o => ({ execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }] } });

test('run / apply: the stored size is the receipt readback { widthTwips, heightTwips, orientation } (stored-package); MISMATCH -> SECTION_SIZE_NOT_STORED; NOT_MEASURED -> SECTION_SIZE_VERIFY_NOT_MEASURED; the preset form is not touched', async () => {
  const s = step({ widthTwips: 15000, heightTwips: 11000 }); const o = ps.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(docOf(P0, L1)); const post = pkg(docOf(NEWL, L1));
  const pv = await D.runSectionSizeStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(pv.status, 'VERIFIED'); assert.deepEqual(pv.stored, { size: { widthTwips: 15000, heightTwips: 11000, orientation: 'landscape' } });
  const live = { id: o.id, status: 'APPLIED', readback: { size: { widthTwips: 15000, heightTwips: 11000 } }, readbackSource: 'live-verify' };
  const done = R.applyStoredReadback(D.applySectionSizeStoredVerify({ ...okReceipt, operations: [live] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readback, done.operations[0].readbackSource], [{ size: { widthTwips: 15000, heightTwips: 11000, orientation: 'landscape' } }, 'stored-package'], 'the stored value replaces the live one (and adds the orientation)');
  // MISMATCH: the engine kept the old size
  const bad = await D.runSectionSizeStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(bad.status, 'MISMATCH'); const rb = D.applySectionSizeStoredVerify({ ...okReceipt }, bad); assert.deepEqual([rb.ok, rb.code], [false, W.WRITE_ERRORS.SECTION_SIZE_NOT_STORED]); assert.match(rb.reason, /does not hold the requested page size/);
  // NOT_MEASURED: no package source / no before-package / unreadable
  const nm = await D.runSectionSizeStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(nm.status, 'NOT_MEASURED');
  const rn = D.applySectionSizeStoredVerify({ ...okReceipt }, nm); assert.deepEqual([rn.ok, rn.code], [false, W.WRITE_ERRORS.SECTION_SIZE_VERIFY_NOT_MEASURED]);
  assert.equal((await D.runSectionSizeStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal((await D.runSectionSizeStoredVerify({ corePropertiesSource: source(zipParts({ 'x': 'y' })), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre })).failureReason, 'stored-section-sizes-unreadable');
  // NEG: a step that was not applied, a save that did not confirm, and the PRESET form -> null (nothing to judge)
  assert.equal(await D.runSectionSizeStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: o.id, status: 'FAILED' }] } }, prePackageBytes: pre }), null);
  assert.equal(await D.runSectionSizeStoredVerify({ corePropertiesSource: source(post), v, r: { ...okReceipt, persistence: { state: 'NOT_CONFIRMED' } }, final: finalOf(o), prePackageBytes: pre }), null);
  const ps0 = step({ width: 12240, height: 15840 }); const o0 = ps.plan(ps0, 0).operation;
  assert.equal(await D.runSectionSizeStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [ps0] } }, r: okReceipt, final: finalOf(o0), prePackageBytes: pre }), null, 'the preset form keeps today\'s behaviour');
  assert.equal(D.applySectionSizeStoredVerify(okReceipt, null), okReceipt);
});

test('readback (live): the arbitrary form reads back in its own keys; the preset form keeps { width, height }', () => {
  const sec = { pageWidth: 15000, pageHeight: 11000 };
  const ev = f => ({ sectionReadAfter: sec, fields: { size: f } });
  const run1 = f => R.applyReadback({ ok: true, operations: [{ id: 's0', status: 'APPLIED' }] }, { execution: { primitiveVerification: [{ verdict: 'PASS', evidence: { ok: true, evidence: ev(f), operationId: 's0' } }] } }, { task: { steps: [{ intent: 'set_page_setup' }] } }).operations[0];
  assert.deepEqual(run1({ width: 15000, height: 11000, form: 'twips' }).readback, { size: { widthTwips: 15000, heightTwips: 11000 } });
  assert.deepEqual(run1({ width: 15000, height: 11000 }).readback, { size: { width: 15000, height: 11000 } });
});

test('WRITE_ERRORS carries both codes; the stored-readback key is registered; the handler judges the size BEFORE the stored readback overlay (structural)', () => {
  assert.equal(W.WRITE_ERRORS.SECTION_SIZE_NOT_STORED, 'SECTION_SIZE_NOT_STORED'); assert.equal(W.WRITE_ERRORS.SECTION_SIZE_VERIFY_NOT_MEASURED, 'SECTION_SIZE_VERIFY_NOT_MEASURED');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-write-execution.cjs'), 'utf8'); const at = t => { const i = src.indexOf(t); assert.notEqual(i, -1, t); return i; };
  assert.ok(at('r = applySectionSizeStoredVerify(') < at('r = applyStoredReadback(r);'));
  const rsrc = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-readback.cjs'), 'utf8'); assert.match(rsrc, /'sectionSizeStored'/);
});
