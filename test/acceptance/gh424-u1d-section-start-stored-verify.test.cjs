'use strict';

/**
 * GH #424 U1d (offline): set_page_setup `startPageNumber` -- the range gate (1..9999; 0 a SEPARATE named refusal, because the engine stores a start of 0 and does NOT continue the previous section -- GH #424 U0b probe), the STORED judge (page-setup.cjs storedSectionStartVerify),
 * its post-save wiring (docx-write-tools.cjs runSectionStartStoredVerify / applySectionStartStoredVerify) on the saved package's `<w:pgNumType>` (section-pgnum-xml.cjs), the two receipt codes and the published schema. The stored packages are the REAL capture documents of GH #424 U0b where one exists
 * (pn_restart: section 1 restarts at 1); the "before" packages are the same documents with the restart element removed -- DERIVED, not captured, and named so.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const { storedSectionPageNumbers } = require('../../src/adapters/docx/section-pgnum-xml.cjs');
const W = require('../../src/server/write-tools.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const FX = path.join(__dirname, '..', 'fixtures', 'gh424-u1b');
const realDoc = k => fs.readFileSync(path.join(FX, k, 'part-word__document.xml'), 'utf8');
const pkg = documentXml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': documentXml });
const stripRestart = xml => xml.replace(/<w:pgNumType\b[^>]*\/?>/g, '');

// ---- the range gate ---------------------------------------------------------------------------------------------------------------------------------------------------------------

test('plan(): 1 and 9999 pass; 0 is refused BY NAME (the engine stores a start of 0, it does not continue); -1, 1.5, 10000, a string and null are refused with the range named', () => {
  const plan = n => ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, startPageNumber: n }, 0);
  assert.equal(plan(1).ok, true); assert.equal(plan(9999).ok, true);
  const nil = plan(0); assert.equal(nil.ok, false); assert.match(nil.detail, /startPageNumber 0 is refused/); assert.match(nil.detail, /does NOT continue/); assert.match(nil.detail, /1\.\.9999/);
  for (const n of [-1, 1.5, 10000, '7', null, NaN]) { const r = plan(n); assert.equal(r.ok, false, String(n)); assert.match(r.detail, /integer 1\.\.9999/, String(n)); assert.doesNotMatch(r.detail, /refused: the engine stores 0/); }
  assert.equal(ps.START_PAGE_NUMBER_MAX, 9999);
});

test('the published schema carries 1..9999 and DOCUMENTS the 0 refusal, the no-clear limit and the stored re-read', () => {
  const p = D.DOCX_STEP_SCHEMAS_ALL.set_page_setup.properties.startPageNumber;
  assert.deepEqual([p.type, p.minimum, p.maximum], ['integer', 1, 9999]); assert.match(p.description, /0 is refused/); assert.match(p.description, /cannot be cleared/); assert.match(p.description, /re-read after the save/);
});

test('the receipt codes exist, with their NOT_MEASURED twin', () => { assert.equal(W.WRITE_ERRORS.SECTION_START_NOT_STORED, 'SECTION_START_NOT_STORED'); assert.equal(W.WRITE_ERRORS.SECTION_START_VERIFY_NOT_MEASURED, 'SECTION_START_VERIFY_NOT_MEASURED'); });

// ---- the judge ---------------------------------------------------------------------------------------------------------------------------------------------------------------------

test('storedSectionStartVerify: VERIFIED when only the requested start of the requested section moved; MISMATCH names a missing write, a moved other section, a changed fmt, a changed count; NOT_MEASURED for an unreadable / mis-sized baseline / no request', () => {
  const op = { sectionIndex: 1, sectionCount: 2, fields: { startPageNumber: 5 } }; const B = [{ start: null, format: null, chapStyle: null }, { start: null, format: 'lowerRoman', chapStyle: null }];
  const mod = (i, f, v) => B.map((x, j) => (j === i ? { ...x, [f]: v } : x));
  assert.equal(ps.storedSectionStartVerify(op, B, mod(1, 'start', 5)).status, 'VERIFIED');
  const missing = ps.storedSectionStartVerify(op, B, B); assert.equal(missing.status, 'MISMATCH'); assert.deepEqual(missing.mismatches, [{ part: 'section[1].start', want: 5, have: null }]);
  assert.deepEqual(ps.storedSectionStartVerify(op, B, mod(1, 'start', 6).map(x => x)).mismatches.map(m => m.have), [6]);
  const other = ps.storedSectionStartVerify(op, B, mod(0, 'start', 3).map((x, j) => (j === 1 ? { ...x, start: 5 } : x))); assert.equal(other.status, 'MISMATCH'); assert.match(other.mismatches[0].part, /section\[0\]\.start \(must not change\)/);
  const fmt = ps.storedSectionStartVerify(op, B, mod(1, 'start', 5).map((x, j) => (j === 1 ? { ...x, format: null } : x))); assert.equal(fmt.status, 'MISMATCH'); assert.match(fmt.mismatches[0].part, /section\[1\]\.format \(must not change\)/);
  assert.equal(ps.storedSectionStartVerify(op, B, [B[0]]).mismatches[0].part, 'section-count');
  assert.equal(ps.storedSectionStartVerify(op, null, B).status, 'NOT_MEASURED'); assert.equal(ps.storedSectionStartVerify(op, [B[0]], [B[0]]).status, 'NOT_MEASURED');
  assert.equal(ps.storedSectionStartVerify({ sectionIndex: 0, sectionCount: 1, fields: { columns: { count: 2, space: 1 } } }, B, B).status, 'NOT_MEASURED');
});

// ---- the wiring: run + apply on the saved package ----------------------------------------------------------------------------------------------------------------------------

const step = { intent: 'set_page_setup', section: { index: 1, of: 2 }, startPageNumber: 1 };
const opId = ps.plan(step, 0).operation.id;
const v = { fileId: '7', task: { steps: [step] } };
const okReceipt = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
const final = status => ({ execution: { appliedOperations: [{ operationId: opId, status }] } });
const source = bytes => ({ readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'gone' }) });
const AFTER = realDoc('pn_restart'); const BEFORE = stripRestart(AFTER); // pn_restart: section 1 restarts at 1 (captured); the before-package is the same document without the element (derived)

test('the stored readers see what the test claims: the captured pn_restart document restarts section 1 at 1, the derived before-package states nothing', () => {
  assert.deepEqual(storedSectionPageNumbers(AFTER).sections.map(s => s.start), [null, 1]); assert.deepEqual(storedSectionPageNumbers(BEFORE).sections.map(s => s.start), [null, null]);
});

test('run + apply: the saved package holds the requested start on exactly the requested section -> VERIFIED, the receipt stays ok and carries persistence.sectionStartStored', async () => {
  const pv = await D.runSectionStartStoredVerify({ corePropertiesSource: source(pkg(AFTER)), v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) });
  assert.equal(pv.status, 'VERIFIED'); const r = D.applySectionStartStoredVerify(okReceipt, pv); assert.equal(r.ok, true); assert.equal(r.persistence.sectionStartStored.status, 'VERIFIED');
});

test('NEGATIVE: the write saved but the package does not hold the start (the saved package is unchanged) -> MISMATCH, ok:false, code SECTION_START_NOT_STORED naming the section', async () => {
  const pv = await D.runSectionStartStoredVerify({ corePropertiesSource: source(pkg(BEFORE)), v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) });
  assert.equal(pv.status, 'MISMATCH'); const r = D.applySectionStartStoredVerify(okReceipt, pv);
  assert.equal(r.ok, false); assert.equal(r.code, 'SECTION_START_NOT_STORED'); assert.match(r.reason, /section\[1\]\.start \(want 1, stored null\)/);
});

test('NEGATIVE: the start landed on the WRONG section (section 0 restarts, section 1 does not) -> MISMATCH on both', async () => {
  const wrong = BEFORE.replace('<w:sectPr>', '<w:sectPr><w:pgNumType w:start="1"/>');
  const pv = await D.runSectionStartStoredVerify({ corePropertiesSource: source(pkg(wrong)), v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) });
  assert.equal(pv.status, 'MISMATCH'); assert.deepEqual(pv.mismatches.map(m => m.part).sort(), ['section[0].start (must not change)', 'section[1].start']);
});

test('NOT_MEASURED (ok:false, SECTION_START_VERIFY_NOT_MEASURED): no package source, no before-package, an unreadable saved package; and null (nothing to judge) when the step was not APPLIED, no start was asked, or the save was not force-save confirmed', async () => {
  const base = { v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) };
  const a = await D.runSectionStartStoredVerify({ ...base, corePropertiesSource: null }); assert.equal(a.failureReason, 'no-broker-package-source');
  const b = await D.runSectionStartStoredVerify({ ...base, corePropertiesSource: source(pkg(AFTER)), prePackageBytes: null }); assert.equal(b.failureReason, 'no-before-package');
  const c = await D.runSectionStartStoredVerify({ ...base, corePropertiesSource: source(null) }); assert.equal(c.status, 'NOT_MEASURED'); assert.equal(c.failureReason, 'gone');
  const r = D.applySectionStartStoredVerify(okReceipt, c); assert.equal(r.ok, false); assert.equal(r.code, 'SECTION_START_VERIFY_NOT_MEASURED');
  assert.equal(await D.runSectionStartStoredVerify({ ...base, corePropertiesSource: source(pkg(AFTER)), final: final('SATISFIED') }), null);
  assert.equal(await D.runSectionStartStoredVerify({ ...base, corePropertiesSource: source(pkg(AFTER)), v: { fileId: '7', task: { steps: [{ intent: 'set_page_setup', section: { index: 1, of: 2 }, type: 'continuous' }] } } }), null);
  assert.equal(await D.runSectionStartStoredVerify({ ...base, corePropertiesSource: source(pkg(AFTER)), r: { ok: true, persistence: { state: 'NOT_CONFIRMED' } } }), null);
  assert.equal(D.applySectionStartStoredVerify(okReceipt, null), okReceipt);
});
