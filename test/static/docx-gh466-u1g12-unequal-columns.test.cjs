'use strict';

/**
 * GH #466 U1-G12 (offline): set_page_setup `columns` also takes UNEQUAL columns { widths: [twips ...], spaces: [twips ...] } (exactly widths.length - 1 gaps) beside the equal { count, space }. LIVE-measured premise (the U1-G12 technique
 * probe, prod DS, u466g12-probe-live.json): ApiSection.SetNotEqualColumns stores w:num / w:equalWidth="0" / one w:col per column (the last column's own space 0), the live getters read it, a repeat is idempotent; the engine refuses a wrong
 * gap COUNT / an empty list / a single column silently and STORES 0, negative and wider-than-the-text widths -- so those are refused HERE before any write. SetEqualColumns on a section that was unequal LEAVES the old <w:col> children:
 * NAMED as a receipt warning (the public API cannot clear them), never a refusal of the equal path. The verdict of an unequal request is the SAVED <w:cols>.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const X = require('../../src/adapters/docx/section-cols-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const UNEQ = { widths: [4320, 2880, 1440], spaces: [360, 360] };
const step = (columns, extra = {}) => ({ intent: 'set_page_setup', section: { index: 0, of: 1 }, columns, ...extra });
const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });
const op = (columns, extra) => ps.plan(step(columns, extra), 0).operation;

// ---- plan ----------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('plan: the equal form is unchanged; the unequal form is accepted (2..12 columns); every malformed shape is a NAMED refusal before any write', () => {
  assert.deepEqual(ps.plan(step({ count: 2, space: 720 }), 0).operation.fields.columns, { count: 2, space: 720 });
  assert.deepEqual(ps.plan(step(UNEQ), 0).operation.fields.columns, UNEQ);
  assert.deepEqual(ps.plan(step({ widths: [3000, 3000], spaces: [500] }), 0).operation.fields.columns, { widths: [3000, 3000], spaces: [500] });
  const bad = (columns, re) => { const r = ps.plan(step(columns), 0); assert.equal(r.ok, false, JSON.stringify(columns)); assert.match(r.detail, re, JSON.stringify(columns)); };
  bad({ widths: [6000], spaces: [] }, /needs 2\.\.12 columns/); bad({ widths: [], spaces: [] }, /needs 2\.\.12 columns/); bad({ widths: Array(13).fill(100), spaces: Array(12).fill(10) }, /needs 2\.\.12 columns/);
  bad({ widths: [3000, 3000, 3000], spaces: [360] }, /exactly widths.length - 1 gaps/); bad({ widths: [3000, 3000], spaces: [360, 360, 360] }, /exactly widths.length - 1 gaps/);
  for (const w of [[3000, 0], [3000, -1000], [3000, 1.5], [3000, '3000']]) bad({ widths: w, spaces: [360] }, /widths entries must be positive integers/);
  for (const g of [0, -360, 360.5]) bad({ widths: [3000, 3000], spaces: [g] }, /spaces entries must be positive integers/);
  bad({ widths: 'x', spaces: [] }, /must be arrays/); bad({ widths: [3000, 3000], spaces: [360], count: 2 }, /exactly \{ count, space \} or exactly \{ widths, spaces \}/); bad({ widths: [3000, 3000] }, /exactly \{ count, space \} or exactly \{ widths, spaces \}/);
  bad({ count: 2 }, /exactly \{ count, space \} or exactly \{ widths, spaces \}/);
});
test('schema: the unequal form validates with the equal one; every malformed shape is refused BEFORE dispatch (PRE_DISPATCH, dispatched:false)', () => {
  for (const c of [{ count: 2, space: 720 }, UNEQ, { widths: [1, 1], spaces: [1] }]) assert.equal(check(step(c)).ok, true, JSON.stringify(c));
  for (const c of [{ widths: [6000], spaces: [] }, { widths: [3000, 3000], spaces: [0] }, { widths: [3000, 3000], spaces: [360, 360] }, { widths: [3000, -3], spaces: [360] }, { widths: [3000, 3000], spaces: [360], count: 2 }, { widths: [3000, 3000], spaces: [3000] }, { widths: [3000, 99999], spaces: [360] }, { widths: Array(13).fill(100), spaces: Array(12).fill(10) }]) {
    const r = check(step(c)); assert.equal(r.ok, false, JSON.stringify(c)); assert.equal(r.stage, 'PRE_DISPATCH', JSON.stringify(c)); assert.equal(r.dispatched, false);
  }
});

// ---- lower --------------------------------------------------------------------------------------------------------------------------------------------------------------------

function run(columns) {
  const calls = []; const sec = new Proxy({}, { get: (_, n) => (...a) => { calls.push([n, ...a]); } });
  const Api = { GetDocument: () => ({ GetSections: () => [sec] }) };
  new Function('Api', ps.commandBody({ family: 'pageSetup', action: 'pageSetup', sectionIndex: 0, sectionCount: 1, fields: { columns } }))(Api);
  return calls;
}
test('lower: the unequal form is ONE SetNotEqualColumns(widths, spaces); the equal form keeps SetEqualColumns (unchanged)', () => {
  assert.deepEqual(run(UNEQ), [['SetNotEqualColumns', [4320, 2880, 1440], [360, 360]]]);
  assert.deepEqual(run({ count: 2, space: 720 }), [['SetEqualColumns', 2, 720]]);
});

// ---- classify / L1 on the live read --------------------------------------------------------------------------------------------------------------------------------------------

const sec = (over = {}) => ({ pageWidth: 11906, pageHeight: 16838, margins: { top: 1440, right: 1270, bottom: 1440, left: 1275 }, columnsCount: 1, columnsSpaces: [708], columnsWidths: [9355], startPageNumber: 1, type: 'nextPage', headerDistance: 708, footerDistance: 708, ...over });
const primaryOf = s => ({ primary: { document: { sections: [s] } } });
test('classify / L1: a live section that already holds the layout is SATISFIED (count, gaps AND widths); anything else APPLY; the verify needs the change to be visible', () => {
  const o = op(UNEQ);
  assert.equal(ps.classify(primaryOf(sec()).primary, o).state, 'APPLY');
  const done = sec({ columnsCount: 3, columnsSpaces: [360, 360], columnsWidths: [4320, 2880, 1440] });
  assert.equal(ps.classify(primaryOf(done).primary, o).state, 'SATISFIED');
  for (const part of [{ columnsCount: 2 }, { columnsSpaces: [360, 400] }, { columnsWidths: [4320, 2880, 1441] }, { columnsSpaces: [360] }]) assert.equal(ps.classify(primaryOf({ ...done, ...part }).primary, o).state, 'APPLY', JSON.stringify(part));
  assert.equal(ps.classify(primaryOf({ ...done, columnsWidths: 'UNOBSERVABLE:no-such-getter' }).primary, o).state, 'FAIL_CLOSED', 'the widths are unreadable -> never a guessed match');
  assert.equal(ps.verifyPrimitive(o, primaryOf(sec()), primaryOf(done)).ok, true); assert.equal(ps.verifyPrimitive(o, primaryOf(sec()), primaryOf(sec())).ok, false, 'NEG: nothing took live');
  assert.equal(ps.classify(primaryOf(sec({ columnsCount: 2, columnsSpaces: [720], columnsWidths: [4318, 4318] })).primary, op({ count: 2, space: 720 })).state, 'SATISFIED', 'the equal request is unchanged');
});
test('classify: widths + gaps wider than the TEXT width (page - left - right; this same step\'s size / margins win) are a named refusal BEFORE any write; the exact fit passes', () => {
  const text = 11906 - 1270 - 1275; // 9361: the UNEQ layout (9360) fits by 1 twip
  assert.equal(ps.classify(primaryOf(sec()).primary, op({ widths: [text - 360 - 1000, 1000], spaces: [360] })).state, 'APPLY', 'an exact fit');
  const over = ps.classify(primaryOf(sec()).primary, op({ widths: [text - 360 - 999, 1000], spaces: [360] }));
  assert.deepEqual([over.state, over.evidence.reason], ['FAIL_CLOSED', `FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-columns-exceed-text-width:${text + 1}>${text}`]);
  assert.equal(ps.classify(primaryOf(sec()).primary, op({ widths: [20000, 20000], spaces: [360] })).state, 'FAIL_CLOSED', 'the measured N6 shape');
  assert.equal(ps.classify(primaryOf(sec()).primary, op({ widths: [6000, 6000], spaces: [360] }, { margins: { top: 0, right: 0, bottom: 0, left: 0 }, size: { widthTwips: 13000, heightTwips: 16000 } })).state, 'APPLY', 'the page / margins this step sets are the text width');
  assert.equal(ps.classify(primaryOf(sec()).primary, op({ widths: [6000, 6000], spaces: [360] }, { margins: { top: 0, right: 1000, bottom: 0, left: 1000 } })).state, 'FAIL_CLOSED', 'NEG: the same step narrows the text area');
  assert.match(ps.classify(primaryOf(sec({ pageWidth: 'UNOBSERVABLE:x' })).primary, op(UNEQ)).evidence.reason, /text-width-unobservable/);
  assert.equal(ps.classify(primaryOf(sec({ pageWidth: 100 })).primary, op({ count: 3, space: 360 })).state, 'APPLY', 'the equal path has no width guard (unchanged)');
});

// ---- the stored reader --------------------------------------------------------------------------------------------------------------------------------------------------------

const COLS_EQ = '<w:cols w:num="2" w:space="720"/>';
const COLS_UN = '<w:cols w:num="3" w:equalWidth="0"><w:col w:w="4320" w:space="360"/><w:col w:w="2880" w:space="360"/><w:col w:w="1440" w:space="0"/></w:cols>';
const COLS_STALE = '<w:cols w:num="2" w:equalWidth="1" w:space="720"><w:col w:w="4320" w:space="360"/><w:col w:w="2880" w:space="360"/><w:col w:w="1440" w:space="0"/></w:cols>';
const sect = (cols, pg = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1270" w:bottom="1440" w:left="1275" w:header="708" w:footer="708" w:gutter="0"/>') => `<w:sectPr>${pg}${cols}</w:sectPr>`;
const docOf = (...c) => `<w:document><w:body>${c.slice(0, -1).map(x => `<w:p><w:pPr>${x}</w:pPr></w:p>`).join('')}${c[c.length - 1]}</w:body></w:document>`;
test('stored reader: <w:cols> and its <w:col> children per section in document order; absent = null; a tracked sectPrChange is cut out; garbage', () => {
  const s = X.storedSectionColumns(docOf(sect(COLS_UN), sect(COLS_EQ), sect(''))).sections;
  assert.deepEqual(s[0].cols, { num: '3', equalWidth: '0', space: null, sep: null, children: [{ w: '4320', space: '360' }, { w: '2880', space: '360' }, { w: '1440', space: '0' }] });
  assert.deepEqual([s[1].cols.num, s[1].cols.space, s[1].cols.children], ['2', '720', []]); assert.equal(s[2].cols, null);
  assert.deepEqual(X.storedSectionColumns(docOf('<w:sectPr><w:cols w:num="2"/><w:sectPrChange w:id="1"><w:sectPr><w:cols w:num="9"/></w:sectPr></w:sectPrChange></w:sectPr>')).sections.map(x => x.cols.num), ['2']);
  assert.deepEqual(X.storedSectionColumns(''), { sections: null, reason: 'document-xml-unreadable' }); assert.equal(X.storedSectionColumns(null).sections, null);
});

// ---- the stored verify ---------------------------------------------------------------------------------------------------------------------------------------------------------

const st = (...c) => { const d = docOf(...c); return { cols: X.storedSectionColumns(d).sections, sizes: require('../../src/adapters/docx/section-size-xml.cjs').storedSectionSizes(d).sections }; };
const PG_SMALL = '<w:pgSz w:w="9000" w:h="16838"/><w:pgMar w:top="1" w:right="1" w:bottom="1" w:left="1"/>';
test('verify: the addressed section holds num / equalWidth 0 / EXACT widths and gaps (the last column\'s own space is the engine\'s); every NEGATIVE is MISMATCH, named', () => {
  const o = op(UNEQ); const before = st(sect(COLS_EQ));
  const ok = ps.storedSectionColumnsVerify(o, before, st(sect(COLS_UN)));
  assert.deepEqual([ok.status, ok.stored, ok.lastColumnSpace], ['VERIFIED', { columns: { count: 3, widths: [4320, 2880, 1440], spaces: [360, 360] } }, '0']);
  const v = cols => ps.storedSectionColumnsVerify(o, before, st(sect(cols)));
  assert.equal(v(COLS_EQ).status, 'MISMATCH', 'nothing stored'); assert.equal(v(COLS_STALE).status, 'MISMATCH', 'an EQUAL layout with children is not the request');
  assert.deepEqual(v(COLS_UN.replace('w:num="3"', 'w:num="2"')).mismatches.map(m => m.part), ['section[0].cols.num']);
  assert.deepEqual(v(COLS_UN.replace('w:equalWidth="0"', 'w:equalWidth="1"')).mismatches.map(m => m.part), ['section[0].cols.equalWidth']);
  assert.deepEqual(v(COLS_UN.replace('w:w="2880"', 'w:w="2000"')).mismatches.map(m => m.part), ['section[0].cols.col[1].w']);
  assert.deepEqual(v(COLS_UN.replace('w:space="360"/><w:col w:w="2880"', 'w:space="999"/><w:col w:w="2880"')).mismatches.map(m => m.part), ['section[0].cols.col[0].space']);
  assert.deepEqual(v('<w:cols w:num="3" w:equalWidth="0"><w:col w:w="4320" w:space="360"/></w:cols>').mismatches.map(m => m.part).slice(0, 1), ['section[0].cols.col-count']);
  assert.equal(v(COLS_UN.replace('w:space="0"/></w:cols>', 'w:space="55"/></w:cols>')).status, 'VERIFIED', 'the last column\'s own space is NOT judged');
  assert.deepEqual(ps.storedSectionColumnsVerify(o, before, st('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>')).mismatches.map(m => m.part).slice(0, 1), ['section[0].cols']);
});
test('verify: every OTHER section, the section count and the addressed section\'s page size / margins must not move (unless this step asks for them); NOT_MEASURED never a guessed verdict', () => {
  const o2 = ps.plan({ ...step(UNEQ), section: { index: 0, of: 2 } }, 0).operation;
  const b2 = st(sect(COLS_EQ), sect(COLS_UN));
  assert.equal(ps.storedSectionColumnsVerify(o2, b2, st(sect(COLS_UN), sect(COLS_UN))).status, 'VERIFIED');
  assert.deepEqual(ps.storedSectionColumnsVerify(o2, b2, st(sect(COLS_UN), sect(COLS_EQ))).mismatches.map(m => m.part), ['section[1].cols (must not change)']);
  assert.deepEqual(ps.storedSectionColumnsVerify(o2, b2, st(sect(COLS_UN, PG_SMALL), sect(COLS_UN))).mismatches.map(m => m.part), ['section[0].size/margins (must not change)']);
  assert.equal(ps.storedSectionColumnsVerify(ps.plan({ ...step(UNEQ, { size: { widthTwips: 9000, heightTwips: 16838 } }), section: { index: 0, of: 2 } }, 0).operation, b2, st(sect(COLS_UN, PG_SMALL), sect(COLS_UN))).mismatches.filter(m => /size/.test(m.part)).length, 0, 'a step that also sets the size: the size is the OTHER verify\'s (sectionSizeStored), not judged here');
  assert.equal(ps.storedSectionColumnsVerify(o2, b2, st(sect(COLS_UN))).status, 'MISMATCH', 'a section vanished');
  assert.equal(ps.storedSectionColumnsVerify(o2, st(sect(COLS_EQ)), st(sect(COLS_UN))).failureReason.startsWith('stored-section-count-before-differs'), true);
  assert.equal(ps.storedSectionColumnsVerify(o2, null, b2).failureReason, 'stored-section-columns-unreadable');
  assert.equal(ps.storedSectionColumnsVerify(ps.plan({ ...step({ count: 2, space: 720 }), section: { index: 0, of: 2 } }, 0).operation, b2, b2).status, 'VERIFIED', 'the equal path has no verdict');
});
test('verify (equal request): no verdict, but the measured stale-<w:col>-children hazard is NAMED; a clean equal layout and an unequal-to-equal without children carry no warning', () => {
  const eq = op({ count: 2, space: 720 });
  const warn = ps.storedSectionColumnsVerify(eq, st(sect(COLS_UN)), st(sect(COLS_STALE)));
  assert.equal(warn.status, 'VERIFIED'); assert.equal(warn.warnings.length, 1); assert.match(warn.warnings[0], /stale-w:col-children: .*\(num=2\) still carries 3 <w:col> children/);
  assert.deepEqual(ps.storedSectionColumnsVerify(eq, st(sect(COLS_UN)), st(sect(COLS_EQ))).warnings, []);
  assert.deepEqual(ps.storedSectionColumnsVerify(eq, st(sect(COLS_EQ)), st(sect(COLS_EQ))).warnings, []);
});

// ---- the handler functions, the receipt and the readback --------------------------------------------------------------------------------------------------------------------------

const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = o => ({ execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }] } });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', 'word/document.xml': xml });
test('run / apply (unequal): the stored layout is the readback (stored-package), MISMATCH -> SECTION_COLUMNS_NOT_STORED, NOT_MEASURED -> SECTION_COLUMNS_VERIFY_NOT_MEASURED; an idempotent / failed / unconfirmed op is untouched', async () => {
  const s = step(UNEQ); const o = ps.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(docOf(sect(COLS_EQ))); const post = pkg(docOf(sect(COLS_UN)));
  const pv = await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.deepEqual([pv.status, pv.stored, pv.checked], ['VERIFIED', { columns: { count: 3, widths: [4320, 2880, 1440], spaces: [360, 360] } }, [o.id]]);
  const done = R.applyStoredReadback(D.applySectionColumnsStoredVerify({ ...okReceipt, operations: [{ id: o.id, status: 'APPLIED', readback: { columns: { count: 3, spaces: [360, 360] } }, readbackSource: 'live-session' }] }, pv));
  assert.equal(done.ok, true); assert.deepEqual(done.operations[0].readback.columns, { count: 3, widths: [4320, 2880, 1440], spaces: [360, 360] }); assert.equal(done.operations[0].readbackSource, 'stored-package');
  const bad = await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  const rb = D.applySectionColumnsStoredVerify({ ...okReceipt }, bad); assert.deepEqual([bad.status, rb.ok, rb.code], ['MISMATCH', false, W.WRITE_ERRORS.SECTION_COLUMNS_NOT_STORED]); assert.match(rb.reason, /does not hold the requested column layout/);
  const nm = await D.runSectionColumnsStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); const rn = D.applySectionColumnsStoredVerify({ ...okReceipt }, nm);
  assert.deepEqual([nm.status, rn.ok, rn.code], ['NOT_MEASURED', false, W.WRITE_ERRORS.SECTION_COLUMNS_VERIFY_NOT_MEASURED]);
  assert.equal((await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal(await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: o.id, status: 'SATISFIED' }] } }, prePackageBytes: pre }), null);
  assert.equal(await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(post), v, r: { ...okReceipt, persistence: { state: 'NOT_CONFIRMED' } }, final: finalOf(o), prePackageBytes: pre }), null);
  assert.equal(D.applySectionColumnsStoredVerify(okReceipt, null), okReceipt);
});
test('run / apply (equal): NO behaviour change for the existing callers -- the receipt stays ok without a source / package; a stale-children warning is recorded and the receipt STAYS ok', async () => {
  const s = step({ count: 2, space: 720 }); const o = ps.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  assert.equal(await D.runSectionColumnsStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pkg(docOf(sect(COLS_UN))) }), null, 'no source: today\'s behaviour');
  assert.equal(await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(pkg(docOf(sect(COLS_EQ)))), v, r: okReceipt, final: finalOf(o), prePackageBytes: null }), null, 'no before-package: today\'s behaviour');
  assert.equal(await D.runSectionColumnsStoredVerify({ corePropertiesSource: { readPackage: async () => ({ ok: false }) }, v, r: okReceipt, final: finalOf(o), prePackageBytes: pkg(docOf(sect(COLS_UN))) }), null);
  const pv = await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(pkg(docOf(sect(COLS_STALE)))), v, r: okReceipt, final: finalOf(o), prePackageBytes: pkg(docOf(sect(COLS_UN))) });
  assert.equal(pv.status, 'VERIFIED'); assert.equal(pv.warnings.length, 1);
  const r = D.applySectionColumnsStoredVerify({ ...okReceipt }, pv); assert.equal(r.ok, true); assert.equal(r.persistence.sectionColumnsStored.warnings.length, 1);
  assert.equal(await D.runSectionColumnsStoredVerify({ corePropertiesSource: source(pkg(docOf(sect(COLS_EQ)))), v: { fileId: '7', task: { steps: [step({ count: 2, space: 720 }, { startPageNumber: 3 })] } }, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: 's0', status: 'FAILED' }] } }, prePackageBytes: pkg(docOf(sect(COLS_EQ))) }), null, 'a failed op is untouched');
});
