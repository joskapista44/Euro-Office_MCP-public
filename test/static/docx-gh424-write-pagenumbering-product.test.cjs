'use strict';

/**
 * GH #424 WRITE (offline): set_page_setup `pageNumbering` { format?, continueFromPrevious? } -- the validate gate (a CLOSED six-name format list,
 * continueFromPrevious only the literal true, at least one required, mutually exclusive with startPageNumber in the same step), the runtime gate
 * (word /14 ONLY -- resolve() refuses, named, off it), lower()/commandBody() (the Bridge call through __eoGh424PageNumberingWrite, flagged ONLY
 * when resolve() proved /14), the Bridge client (ds-bridge.cjs, fail-closed receipt checking), the driver wiring (client-only prelude +
 * pre-dispatch refusal), the dispatch TRACE (docx-driver.cjs lifts it onto the dispatch result as `pageNumbering`), the stored judge
 * (page-setup.cjs storedSectionPageNumberingVerify, the SAME <w:pgNumType> storedSectionStartVerify already reads), its post-save wiring
 * (docx-write-tools.cjs runSectionPageNumberingStoredVerify / applySectionPageNumberingStoredVerify), the two receipt codes, the published
 * schema, and the two L1/L3 special cases a field with NO live getter needs (verifyPrimitive excludes it from the live gate; verifyPreservationCore
 * excludes startPageNumber from the "must stay unchanged" axis when continueFromPrevious is requested, since both write the same attribute).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const { storedSectionPageNumbers } = require('../../src/adapters/docx/section-pgnum-xml.cjs');
const RI = require('../../src/core/runtime-identity.cjs');
const DR = require('../../src/drivers/eurooffice/docx-driver.cjs');
const BR = require('../../src/drivers/eurooffice/ds-bridge.cjs');
const inv = require('../../src/adapters/docx/inventory.cjs');
const W = require('../../src/server/write-tools.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const ID = 'docx.section.pageNumbering.write/v1';

// ---- the validate gate --------------------------------------------------------------------------------------------------------------------

test('plan(): format alone / continueFromPrevious alone / both together are accepted; an empty object, an out-of-list name, a non-true continueFromPrevious, an unknown key and no field at all are refused, named', () => {
  const p = pn => ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: pn }, 0);
  assert.equal(p({ format: 'decimal' }).ok, true);
  assert.equal(p({ continueFromPrevious: true }).ok, true);
  assert.equal(p({ format: 'upperRoman', continueFromPrevious: true }).ok, true);
  for (const name of ['decimal', 'lowerLetter', 'lowerRoman', 'none', 'upperLetter', 'upperRoman']) assert.equal(p({ format: name }).ok, true, name);
  assert.equal(p({}).ok, false);
  const bad1 = p({ format: 'zzz' }); assert.equal(bad1.ok, false); assert.match(bad1.detail, /format must be one of/);
  const bad2 = p({ continueFromPrevious: false }); assert.equal(bad2.ok, false); assert.match(bad2.detail, /must be literally true/);
  const bad3 = p({ continueFromPrevious: 1 }); assert.equal(bad3.ok, false);
  const bad4 = p({ format: 'decimal', extra: 1 }); assert.equal(bad4.ok, false); assert.match(bad4.detail, /accepts only format \/ continueFromPrevious/);
  assert.equal(p(null).ok, false); assert.equal(p('decimal').ok, false); assert.equal(p([]).ok, false);
});

test('plan(): continueFromPrevious + startPageNumber in the SAME step is refused, named -- the attribute clash; format + startPageNumber together is fine (different attributes)', () => {
  const both = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: { continueFromPrevious: true }, startPageNumber: 5 }, 0);
  assert.equal(both.ok, false); assert.match(both.detail, /pgNumType w:start.*one clears it, the other sets a literal value/);
  const ok = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: { format: 'decimal' }, startPageNumber: 5 }, 0);
  assert.equal(ok.ok, true);
});

test('the published schema: a CLOSED six-name format enum, continueFromPrevious const true, additionalProperties false; the "no field at all" message names pageNumbering too', () => {
  const sch = D.DOCX_STEP_SCHEMAS_ALL.set_page_setup.properties.pageNumbering;
  assert.deepEqual([...sch.properties.format.enum].sort(), ['decimal', 'lowerLetter', 'lowerRoman', 'none', 'upperLetter', 'upperRoman']);
  assert.equal(sch.properties.continueFromPrevious.const, true);
  assert.equal(sch.additionalProperties, false);
  const none = D.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'set_page_setup', section: { index: 0, of: 1 } }] } });
  assert.match(JSON.stringify(none), /pageNumbering/);
});

test('the receipt codes exist, with their NOT_MEASURED twin', () => {
  assert.equal(W.WRITE_ERRORS.PAGE_NUMBERING_NOT_STORED, 'PAGE_NUMBERING_NOT_STORED');
  assert.equal(W.WRITE_ERRORS.PAGE_NUMBERING_VERIFY_NOT_MEASURED, 'PAGE_NUMBERING_VERIFY_NOT_MEASURED');
});

// ---- the runtime gate ----------------------------------------------------------------------------------------------------------------------

const sec = (over = {}) => ({ pageWidth: 11906, pageHeight: 16838, margins: { top: 1440, right: 1270, bottom: 1440, left: 1275 }, columnsCount: 1, columnsSpaces: [], columnsWidths: [], startPageNumber: 1, type: 'nextPage', headerDistance: 708, footerDistance: 708, ...over });
const primary = gate => ({ document: { sections: [sec()] }, ...(gate === undefined ? {} : { internalGate: gate }) });
const op = (pn, extra = {}) => ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: pn, ...extra }, 0).operation;
const targetOf = (pn, gate, extra) => { const o = op(pn, extra); const r = ps.resolve(primary(gate), null, { operation: o }); return { o, r }; };

test('gate list: the capability is word /14+ (two entries: the /15 Bridge block carries every /14 capability), and the driver key is true on /14 and /15, false on /13 and with no runtime', () => {
  // GH #441 U-AF2: /17 widens this list too (build-rev17.py's substitution is scoped to the new
  // docx.shape.textbox.autofit.write/v1 handler alone, so pageNumberingWrite stays byte-identical on it).
  assert.equal(RI.DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES.length, 6); // GH #507 U19: /19 carries every /18 capability too // GH #453 D U2: /18 carries every /14 capability too // GH #453 C U2: /16 carries every /14 capability too
  assert.equal(DR.internalGateOf(RI.DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS[0].replace(/\/14$/, '/17')).pageNumberingWriteBridge, true, 'GH #441 U-AF2: /17 carries every /14, /15 and /16 capability');
  assert.equal(DR.internalGateOf(RI.DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS[0].replace(/\/14$/, '/16')).pageNumberingWriteBridge, true, 'GH #453 C U2: /16 carries every /14 capability');
  const r14 = RI.DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS[0];
  assert.match(r14, /\/14$/);
  assert.equal(DR.internalGateOf(r14).pageNumberingWriteBridge, true);
  assert.equal(DR.internalGateOf(r14.replace(/\/14$/, '/15')).pageNumberingWriteBridge, true, 'GH #422 U7: /15 carries every /14 capability');
  assert.equal(DR.internalGateOf(r14.replace(/\/14$/, '/13')).pageNumberingWriteBridge, false, 'NEG: /13 is not on the list');
  assert.equal(DR.internalGateOf(null).pageNumberingWriteBridge, false);
  assert.equal(inv.internalGateOf({ internalGate: DR.internalGateOf(r14) }).pageNumberingWriteBridge, true, 'the inventory copy carries the key (the whitelist-drop class)');
});

test('resolve: a pageNumbering request on a runtime that proved /14 sets target.bridgePageNumberingWrite; unproven / no gate at all is refused, named, before dispatch', () => {
  const on = targetOf({ format: 'decimal' }, { pageNumberingWriteBridge: true });
  assert.equal(on.r.ok, true); assert.equal(on.r.target.bridgePageNumberingWrite, true);
  const off = targetOf({ format: 'decimal' }, { pageNumberingWriteBridge: false });
  assert.equal(off.r.ok, false); assert.equal(off.r.ambiguity, 'PAGE_SETUP_PAGENUMBERING_RUNTIME_NOT_PROVEN');
  const none = targetOf({ format: 'decimal' }, undefined);
  assert.equal(none.r.ok, false); assert.equal(none.r.ambiguity, 'PAGE_SETUP_PAGENUMBERING_RUNTIME_NOT_PROVEN');
  // NEG: a request with NO pageNumbering field is unaffected by a missing/false gate
  const other = targetOf(undefined, { pageNumberingWriteBridge: false }, { pageNumbering: undefined, type: 'continuous' });
  assert.equal(other.r.ok, true); assert.equal('bridgePageNumberingWrite' in other.r.target, false);
});

test('lower: the Bridge flag is on meta ONLY for the proven case', () => {
  const on = targetOf({ format: 'decimal' }, { pageNumberingWriteBridge: true });
  assert.equal(ps.lower(on.o, on.r.target).meta.bridgePageNumberingWrite, true);
});

// ---- commandBody --------------------------------------------------------------------------------------------------------------------------

function run(meta, fn) {
  const calls = []; const sec0 = new Proxy({}, { get: (_, n) => (...a) => { calls.push([n, ...a]); } });
  const Api = { GetDocument: () => ({ GetSections: () => [sec0] }) };
  return new Function('Api', '__eoGh424PageNumberingWrite', ps.commandBody(meta))(Api, fn || ((a) => { calls.push(['PAGENUM', a]); return { ok: true, applied: ['pagenum-format-set'] }; }));
}
const base = { family: 'pageSetup', action: 'pageSetup', sectionIndex: 0, sectionCount: 1 };

test('commandBody: the pageNumbering Bridge call receives the format AND/OR continueFromPrevious the request names, nothing more; an unflagged command never calls it', () => {
  let got = null;
  const fn = a => { got = a; return { ok: true, applied: [] }; };
  run({ ...base, fields: { pageNumbering: { format: 'lowerRoman' } }, bridgePageNumberingWrite: true }, fn);
  assert.deepEqual(got, { section: 0, format: 'lowerRoman' });
  got = null;
  run({ ...base, fields: { pageNumbering: { continueFromPrevious: true } }, bridgePageNumberingWrite: true }, fn);
  assert.deepEqual(got, { section: 0, continueFromPrevious: true });
  got = null;
  run({ ...base, fields: { pageNumbering: { format: 'none', continueFromPrevious: true } }, bridgePageNumberingWrite: true }, fn);
  assert.deepEqual(got, { section: 0, format: 'none', continueFromPrevious: true });
  let called = false;
  run({ ...base, fields: { pageNumbering: { format: 'decimal' } } }, () => { called = true; return { ok: true }; });
  assert.equal(called, false, 'NEG: unflagged (no runtime proof) never calls the Bridge');
});

test('TRACE: the flagged command RETURNS the Bridge call\'s own result as pageNumbering (applied / a named refusal / threw); an unflagged command returns nothing', () => {
  const refusal = { ok: false, stage: 'bridge-write', reason: 'BRIDGE:unsupported-format', mutation: 'NONE' };
  assert.deepEqual(run({ ...base, fields: { pageNumbering: { format: 'decimal' } }, bridgePageNumberingWrite: true }, () => refusal), { pageNumbering: refusal });
  assert.deepEqual(run({ ...base, fields: { pageNumbering: { format: 'decimal' } }, bridgePageNumberingWrite: true }, () => ({ ok: true, applied: ['pagenum-format-set'] })), { pageNumbering: { ok: true, applied: ['pagenum-format-set'] } });
  assert.deepEqual(run({ ...base, fields: { pageNumbering: { format: 'decimal' } }, bridgePageNumberingWrite: true }, () => { throw new Error('boom'); }), { pageNumbering: { ok: false, stage: 'threw', reason: 'boom' } });
  assert.equal(run({ ...base, fields: { pageNumbering: { format: 'decimal' } } }, () => refusal), undefined, 'NEG: unflagged');
});

// ---- the Bridge client (ds-bridge.cjs) -- fail-closed receipt checking --------------------------------------------------------------------

const client = bridge => new Function('bridge', `${BR.BRIDGE_PAGENUMBERING_WRITE_CLIENT_SRC}; return __eoBridgePageNumberingWrite(bridge, ${JSON.stringify(ID)}, { section: 0 });`)(bridge);
const wr = r => ({ write: () => r });
test('client: the write receipt is checked field by field; every refusal is named, mutation NONE only BEFORE the setter ran', () => {
  assert.deepEqual(client(wr({ ok: true, value: { section: 0, applied: ['pagenum-format-set'] } })), { ok: true, applied: ['pagenum-format-set'] });
  assert.deepEqual(client(wr({ ok: true, value: { section: 0, applied: ['pagenum-format-set', 'pagenum-continue-cleared'] } })), { ok: true, applied: ['pagenum-format-set', 'pagenum-continue-cleared'] });
  for (const bad of [
    { section: 1, applied: ['pagenum-format-set'] },
    { section: 0, applied: [] },
    { section: 0, applied: ['bogus-step'] },
    { section: 0, applied: 'pagenum-format-set' },
    { section: 0, applied: ['pagenum-format-set'], extra: 1 }]) {
    const r = client(wr({ ok: true, value: bad })); assert.equal(r.ok, false, JSON.stringify(bad)); assert.equal(r.reason, 'UNEXPECTED_SHAPE'); assert.equal(r.mutation, 'UNKNOWN');
  }
  for (const reason of ['bad-args', 'document-unavailable', 'section-not-found', 'unsupported-format', 'internal-missing']) { const r = client(wr({ ok: false, reason })); assert.deepEqual([r.reason, r.mutation, r.uncertain], ['BRIDGE:' + reason, 'NONE', false]); }
  for (const reason of ['write-threw']) { const r = client(wr({ ok: false, reason })); assert.deepEqual([r.reason, r.mutation, r.uncertain], ['BRIDGE:' + reason, 'UNKNOWN', true]); }
  assert.equal(client({ write: () => { throw new Error('x'); } }).reason, 'BRIDGE_THREW');
});

test('driver: the client-only prelude names the capability + the /14 gate entry, and the pre-dispatch refusal refuses a flagged command off /14 (named, dispatched:false)', () => {
  const src = DR.gh424PageNumberingWriteClientOnly();
  assert.ok(src.includes(ID)); assert.ok(src.includes('__eoGh424PageNumberingWrite')); assert.ok(src.includes(BR.BRIDGE_PAGENUMBERING_WRITE_CLIENT_SRC.trim().split('\n')[0]));
  assert.equal(BR.BRIDGE_WRITES.PAGENUMBERING_WRITE.id, ID);
  const cmd = { meta: { bridgePageNumberingWrite: true } };
  const r14 = RI.DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS[0];
  assert.equal(DR.internalWriteRefusal(cmd, r14), null, 'POS: /14 passes');
  const ref = DR.internalWriteRefusal(cmd, r14.replace(/\/14$/, '/13'));
  assert.deepEqual([ref.ok, ref.dispatched, ref.outcome], [false, false, 'gh424-pagenumbering-write-runtime-not-proven']);
  assert.equal(DR.internalWriteRefusal({ meta: {} }, r14.replace(/\/14$/, '/13')), null, 'NEG: an unflagged command is untouched off /14');
});

// ---- L1 / L3 special cases: no live getter --------------------------------------------------------------------------------------------------

test('verifyPrimitive: a pageNumbering-ONLY request passes L1 trivially (ok:true) -- there is no live getter to contradict it, the stored verify is the real judge', () => {
  const o = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: { format: 'decimal' } }, 0).operation;
  const before = { primary: { document: { sections: [sec()] } } }; const after = { primary: { document: { sections: [sec()] } } };
  assert.equal(ps.verifyPrimitive(o, before, after).ok, true);
});

test('verifyPrimitive: pageNumbering co-requested with a LIVE field still properly judges the live field (the live gate is not disabled entirely, only the one unmeasurable field is excluded)', () => {
  const o = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: { format: 'decimal' }, type: 'continuous' }, 0).operation;
  const before = { primary: { document: { sections: [sec({ type: 'nextPage' })] } } };
  const afterGood = { primary: { document: { sections: [sec({ type: 'continuous' })] } } };
  const afterBad = { primary: { document: { sections: [sec({ type: 'nextPage' })] } } };
  assert.equal(ps.verifyPrimitive(o, before, afterGood).ok, true);
  assert.equal(ps.verifyPrimitive(o, before, afterBad).ok, false, 'NEG: the live field did not actually move');
});

test('verifyPreservation (L3): continueFromPrevious excludes startPageNumber from the "must stay unchanged" axis (both write the SAME attribute); format alone does NOT exclude it', () => {
  const oCont = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: { continueFromPrevious: true } }, 0).operation;
  const before = { primary: { document: { sections: [sec({ startPageNumber: 5 })] } } };
  const afterCleared = { primary: { document: { sections: [sec({ startPageNumber: null })] } } };
  assert.equal(ps.verifyPreservation(oCont, before, afterCleared).ok, true, 'startPageNumber moving from 5 to null is NOT flagged as an unrequested change');
  const oFmt = ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: { format: 'decimal' } }, 0).operation;
  const afterMoved = { primary: { document: { sections: [sec({ startPageNumber: 99 })] } } };
  const r = ps.verifyPreservation(oFmt, before, afterMoved);
  assert.equal(r.ok, false, 'NEG: format alone does NOT exempt startPageNumber -- an unrelated move is still caught');
  assert.ok(r.evidence.changedOwnSectionFields.includes('startPageNumber'));
});

// ---- the judge: storedSectionPageNumberingVerify --------------------------------------------------------------------------------------------

test('storedSectionPageNumberingVerify: format-only VERIFIED when only the requested section\'s fmt moved and start/chapStyle/other sections are untouched; MISMATCH otherwise; NOT_MEASURED for an unreadable / mis-sized baseline / no request', () => {
  const opFmt = { sectionIndex: 1, sectionCount: 2, fields: { pageNumbering: { format: 'lowerRoman' } } };
  const B = [{ start: null, format: null, chapStyle: null }, { start: 3, format: 'decimal', chapStyle: null }];
  const mod = (i, f, v) => B.map((x, j) => (j === i ? { ...x, [f]: v } : x));
  assert.equal(ps.storedSectionPageNumberingVerify(opFmt, B, mod(1, 'format', 'lowerRoman')).status, 'VERIFIED');
  const missing = ps.storedSectionPageNumberingVerify(opFmt, B, B); assert.equal(missing.status, 'MISMATCH'); assert.deepEqual(missing.mismatches, [{ part: 'section[1].format', want: 'lowerRoman', have: 'decimal' }]);
  const movedStart = ps.storedSectionPageNumberingVerify(opFmt, B, mod(1, 'format', 'lowerRoman').map((x, j) => (j === 1 ? { ...x, start: 9 } : x)));
  assert.equal(movedStart.status, 'MISMATCH'); assert.match(movedStart.mismatches[0].part, /section\[1\]\.start \(must not change\)/);
  const other = ps.storedSectionPageNumberingVerify(opFmt, B, mod(1, 'format', 'lowerRoman').map((x, j) => (j === 0 ? { ...x, format: 'none' } : x)));
  assert.equal(other.status, 'MISMATCH'); assert.match(other.mismatches[0].part, /section\[0\]\.format \(must not change\)/);
  assert.equal(ps.storedSectionPageNumberingVerify(opFmt, B, [B[0]]).mismatches[0].part, 'section-count');
  assert.equal(ps.storedSectionPageNumberingVerify(opFmt, null, B).status, 'NOT_MEASURED');
  assert.equal(ps.storedSectionPageNumberingVerify(opFmt, [B[0]], [B[0]]).status, 'NOT_MEASURED');
  assert.equal(ps.storedSectionPageNumberingVerify({ sectionIndex: 0, sectionCount: 1, fields: { type: 'continuous' } }, B, B).status, 'NOT_MEASURED');
});

test('storedSectionPageNumberingVerify: continueFromPrevious-only VERIFIED when start becomes exactly null (the engine\'s -1 sentinel) and format/chapStyle/other sections are untouched; MISMATCH when start stays stated', () => {
  const opCont = { sectionIndex: 1, sectionCount: 2, fields: { pageNumbering: { continueFromPrevious: true } } };
  const B = [{ start: null, format: null, chapStyle: null }, { start: 5, format: 'decimal', chapStyle: null }];
  const cleared = B.map((x, j) => (j === 1 ? { ...x, start: null } : x));
  assert.equal(ps.storedSectionPageNumberingVerify(opCont, B, cleared).status, 'VERIFIED');
  const stillStated = ps.storedSectionPageNumberingVerify(opCont, B, B); assert.equal(stillStated.status, 'MISMATCH'); assert.deepEqual(stillStated.mismatches, [{ part: 'section[1].start', want: null, have: 5 }]);
});

test('storedSectionPageNumberingVerify: combined { format, continueFromPrevious } in ONE request VERIFIED when BOTH moved correctly; MISMATCH when only one did', () => {
  const opBoth = { sectionIndex: 0, sectionCount: 1, fields: { pageNumbering: { format: 'upperRoman', continueFromPrevious: true } } };
  const B = [{ start: 2, format: 'decimal', chapStyle: null }];
  assert.equal(ps.storedSectionPageNumberingVerify(opBoth, B, [{ start: null, format: 'upperRoman', chapStyle: null }]).status, 'VERIFIED');
  assert.equal(ps.storedSectionPageNumberingVerify(opBoth, B, [{ start: null, format: 'decimal', chapStyle: null }]).status, 'MISMATCH', 'format did not move');
  assert.equal(ps.storedSectionPageNumberingVerify(opBoth, B, [{ start: 2, format: 'upperRoman', chapStyle: null }]).status, 'MISMATCH', 'start did not clear');
});

// ---- the wiring: run + apply on the saved package -------------------------------------------------------------------------------------------

const pkg = documentXml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': documentXml });
const sect = (start, fmt) => `<w:sectPr>${start !== null || fmt !== null ? `<w:pgNumType${fmt !== null ? ` w:fmt="${fmt}"` : ''}${start !== null ? ` w:start="${start}"` : ''}/>` : ''}</w:sectPr>`;
const doc = (...sections) => `<w:document><w:body>${sections.slice(0, -1).map(s => `<w:p>${s}</w:p>`).join('')}${sections[sections.length - 1]}</w:body></w:document>`;

const step = { intent: 'set_page_setup', section: { index: 1, of: 2 }, pageNumbering: { format: 'lowerRoman' } };
const opId = ps.plan(step, 0).operation.id;
const v = { fileId: '9', task: { steps: [step] } };
const okReceipt = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
const final = status => ({ execution: { appliedOperations: [{ operationId: opId, status }] } });
const source = bytes => ({ readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'gone' }) });
const BEFORE = doc(sect(null, 'decimal'), sect(3, 'decimal'));
const AFTER = doc(sect(null, 'decimal'), sect(3, 'lowerRoman'));

test('the stored readers see what the test claims: BEFORE has decimal on both sections; AFTER has lowerRoman on section 1 only', () => {
  assert.deepEqual(storedSectionPageNumbers(BEFORE).sections.map(s => s.format), ['decimal', 'decimal']);
  assert.deepEqual(storedSectionPageNumbers(AFTER).sections.map(s => s.format), ['decimal', 'lowerRoman']);
});

test('run + apply: the saved package holds the requested format on exactly the requested section -> VERIFIED, the receipt stays ok and carries persistence.sectionPageNumberingStored', async () => {
  const pv = await D.runSectionPageNumberingStoredVerify({ corePropertiesSource: source(pkg(AFTER)), v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) });
  assert.equal(pv.status, 'VERIFIED'); const r = D.applySectionPageNumberingStoredVerify(okReceipt, pv); assert.equal(r.ok, true); assert.equal(r.persistence.sectionPageNumberingStored.status, 'VERIFIED');
});

test('NEGATIVE: the write saved but the package does not hold the format (unchanged) -> MISMATCH, ok:false, code PAGE_NUMBERING_NOT_STORED naming the section', async () => {
  const pv = await D.runSectionPageNumberingStoredVerify({ corePropertiesSource: source(pkg(BEFORE)), v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) });
  assert.equal(pv.status, 'MISMATCH'); const r = D.applySectionPageNumberingStoredVerify(okReceipt, pv);
  assert.equal(r.ok, false); assert.equal(r.code, 'PAGE_NUMBERING_NOT_STORED'); assert.match(r.reason, /section\[1\]\.format \(want "lowerRoman", stored "decimal"\)/);
});

test('NOT_MEASURED (ok:false, PAGE_NUMBERING_VERIFY_NOT_MEASURED): no package source, no before-package, an unreadable saved package; and null (nothing to judge) when the step was not APPLIED, no pageNumbering was asked, or the save was not force-save confirmed', async () => {
  const bse = { v, r: okReceipt, final: final('APPLIED'), prePackageBytes: pkg(BEFORE) };
  const a = await D.runSectionPageNumberingStoredVerify({ ...bse, corePropertiesSource: null }); assert.equal(a.failureReason, 'no-broker-package-source');
  const b = await D.runSectionPageNumberingStoredVerify({ ...bse, corePropertiesSource: source(pkg(AFTER)), prePackageBytes: null }); assert.equal(b.failureReason, 'no-before-package');
  const c = await D.runSectionPageNumberingStoredVerify({ ...bse, corePropertiesSource: source(null) }); assert.equal(c.status, 'NOT_MEASURED'); assert.equal(c.failureReason, 'gone');
  const r = D.applySectionPageNumberingStoredVerify(okReceipt, c); assert.equal(r.ok, false); assert.equal(r.code, 'PAGE_NUMBERING_VERIFY_NOT_MEASURED');
  assert.equal(await D.runSectionPageNumberingStoredVerify({ ...bse, corePropertiesSource: source(pkg(AFTER)), final: final('SATISFIED') }), null);
  assert.equal(await D.runSectionPageNumberingStoredVerify({ ...bse, corePropertiesSource: source(pkg(AFTER)), v: { fileId: '9', task: { steps: [{ intent: 'set_page_setup', section: { index: 1, of: 2 }, type: 'continuous' }] } } }), null);
  assert.equal(await D.runSectionPageNumberingStoredVerify({ ...bse, corePropertiesSource: source(pkg(AFTER)), r: { ok: true, persistence: { state: 'NOT_CONFIRMED' } } }), null);
  assert.equal(D.applySectionPageNumberingStoredVerify(okReceipt, null), okReceipt);
});

// ---- wholeTaskChecks (L2) -- : the the production host LIVE finding that every pageNumbering
// write reported EXECUTION_FAILED, even though the write APPLIED and the stored package held the
// requested value. Root cause (code-read, not a guess): fieldMatches returns `false` for
// 'pageNumbering' ALWAYS (no live getter exists) -- verifyPrimitive already excludes it from the
// live-fields axis, but wholeTaskChecks called sectionState on the UNFILTERED op.fields, so
// `done` was always false for ANY task touching pageNumbering, regardless of what the write did.
test('wholeTaskChecks: a pageNumbering-only request passes (no live field left to check -- the stored verify is the sole evidence for that field, same exclusion verifyPrimitive already uses)', () => {
  const o = op({ format: 'decimal' });
  const check = ps.wholeTaskChecks(o, { primary: primary() })[0];
  assert.equal(check.ok, true, JSON.stringify(check));
});

test('RED CONTROL: fieldMatches never matches pageNumbering (the exact mechanism that caused the regression) -- resolved indirectly, since fieldMatches/sectionState are not exported: a request with pageNumbering PLUS a live field (type) that does NOT yet match must still report ok:false (the live field is NOT silently exempted)', () => {
  const o = op({ format: 'decimal' }, { type: 'continuous' });
  // the baseline section's own type is 'nextPage' (sec's default) -- the request asks for
  // 'continuous', which the live observation below does NOT carry, so the live 'type' axis must
  // still fail this check; only pageNumbering itself is excluded, not every field alongside it.
  const check = ps.wholeTaskChecks(o, { primary: primary() })[0];
  assert.equal(check.ok, false, JSON.stringify(check));
});

test('wholeTaskChecks: a pageNumbering request WITH a live field that DOES already match (type already continuous) passes -- both axes satisfied, not just the excluded one', () => {
  const o = op({ format: 'decimal' }, { type: 'continuous' });
  const matchingPrimary = { document: { sections: [sec({ type: 'continuous' })] } };
  const check = ps.wholeTaskChecks(o, { primary: matchingPrimary })[0];
  assert.equal(check.ok, true, JSON.stringify(check));
});

test('wholeTaskChecks: an UNREADABLE section state (section count mismatch) still fails, pageNumbering-only or not -- the exclusion never masks a structurally broken observation', () => {
  const o = op({ format: 'decimal' });
  const brokenPrimary = { document: { sections: [sec(), sec()] } }; // op.sectionCount is 1 (from `op()`'s own `section: { index: 0, of: 1 }`), observation reports 2
  const check = ps.wholeTaskChecks(o, { primary: brokenPrimary })[0];
  assert.equal(check.ok, false, JSON.stringify(check));
});

// ---- GH #424 WRITE no-op retry: resolveStoredPageNumberingSteps + classify SATISFIED (card
// the second LIVE /14 window) -----------------------------------------
// TWO rounds failed with 'task-persistence-barrier-failed' on a genuinely NO-OP write (F1: decimal
// requested on an already-decimal/no-fmt section; F4: the SAME request repeated) -- the SAME class
// GH #466 U1-G8's storedRowFlagsHold already fixed for set_table_dimensions rowFlags-only steps: a
// no-op write never advances the document's version, so the save barrier that waits for one cannot
// succeed. Here the SAME pre-dispatch SATISFIED path is built for pageNumbering, from the BEFORE
// package's own stored <w:pgNumType> (storedSectionPageNumbers, re-read for the request's section).

const rawStep = (pn, extra = {}) => ({ intent: 'set_page_setup', section: { index: 0, of: 1 }, pageNumbering: pn, ...extra });
const taskOf = (...steps) => ({ id: 't', steps });
const holdPN = (t, bytes) => D.resolveStoredPageNumberingSteps(t, bytes);

test('resolveStoredPageNumberingSteps: format already decimal (no stored fmt attribute) -> the step is marked; the marked step plans with storedPageNumberingHolds', () => {
  const t = taskOf(rawStep({ format: 'decimal' }));
  const out = holdPN(t, pkg(doc(sect(null, null))));
  assert.notEqual(out, t); assert.equal(out.steps[0].storedPageNumberingHold, true);
  assert.equal(ps.plan(out.steps[0], 0).operation.storedPageNumberingHolds, true);
  assert.equal('storedPageNumberingHolds' in ps.plan(t.steps[0], 0).operation, false, 'NEG: an unmarked step carries nothing');
});

test('resolveStoredPageNumberingSteps: continueFromPrevious already true (no stored start) -> marked; format+continue together marked only when BOTH already hold', () => {
  const a = taskOf(rawStep({ continueFromPrevious: true }));
  assert.equal(holdPN(a, pkg(doc(sect(null, 'lowerRoman')))).steps[0].storedPageNumberingHold, true);
  const b = taskOf(rawStep({ format: 'lowerRoman', continueFromPrevious: true }));
  assert.equal(holdPN(b, pkg(doc(sect(null, 'lowerRoman')))).steps[0].storedPageNumberingHold, true);
});

test('resolveStoredPageNumberingSteps: a RETRY (the SAME before-package asked twice, two unrelated task objects) marks both -- no state leaks between calls', () => {
  const bytes = pkg(doc(sect(null, 'lowerRoman')));
  assert.equal(holdPN(taskOf(rawStep({ format: 'lowerRoman' })), bytes).steps[0].storedPageNumberingHold, true);
  assert.equal(holdPN(taskOf(rawStep({ format: 'lowerRoman' })), bytes).steps[0].storedPageNumberingHold, true);
});

test('resolveStoredPageNumberingSteps NEG: any difference / any doubt leaves the SAME task object (the ordinary APPLY path)', () => {
  const same = (t, bytes, why) => assert.equal(holdPN(t, bytes), t, why);
  same(taskOf(rawStep({ format: 'decimal' })), pkg(doc(sect(null, 'lowerRoman'))), 'stored lowerRoman, request decimal');
  same(taskOf(rawStep({ continueFromPrevious: true })), pkg(doc(sect(5, null))), 'stored start=5, request continue');
  same(taskOf(rawStep({ format: 'lowerRoman', continueFromPrevious: true })), pkg(doc(sect(5, 'lowerRoman'))), 'format matches but start does not');
  same(taskOf(rawStep({ format: 'decimal' })), null, 'no before-package');
  same(taskOf(rawStep({ format: 'decimal' })), Buffer.from('not a zip'), 'unreadable package');
  same(taskOf(rawStep({ format: 'decimal' }, { section: { index: 2, of: 3 } })), pkg(doc(sect(null, null))), 'section count mismatch (before has 1, request names 3)');
  same(taskOf(rawStep({ format: 'decimal' }, { startPageNumber: 7 })), pkg(doc(sect(null, null))), 'a MIXED step has a live write to do (a real change)');
  same(taskOf({ intent: 'format_text', text: 'x' }), pkg(doc(sect(null, null))), 'another intent');
});

test('resolveStoredPageNumberingSteps: only the step that holds is marked in a multi-step task; a REAL change (different format) is left untouched -> APPLY', () => {
  const t = taskOf(rawStep({ format: 'decimal' }), rawStep({ format: 'lowerRoman' }));
  const out = holdPN(t, pkg(doc(sect(null, null))));
  assert.deepEqual(out.steps.map(s => s.storedPageNumberingHold === true), [true, false]);
});

test('the marker is INTERNAL: a caller\'s request carrying it is refused before any dispatch; plan() accepts it only as true beside pageNumbering', () => {
  const v = D.validateDocxWriteRequest({ fileId: '1', task: taskOf(rawStep({ format: 'decimal' }, { storedPageNumberingHold: true })) });
  assert.equal(v.ok, false, JSON.stringify(v).slice(0, 200));
  assert.equal(ps.plan(rawStep({ format: 'decimal' }, { storedPageNumberingHold: false }), 0).ok, false);
  assert.equal(ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 1 }, startPageNumber: 7, storedPageNumberingHold: true }, 0).ok, false);
});

test('classify: storedPageNumberingHolds + a pageNumbering-only op -> SATISFIED (stored proof), WITHOUT needing the runtime Bridge gate (no write happens, so the Bridge is irrelevant); unmarked -> APPLY', () => {
  const marked = ps.plan(rawStep({ format: 'decimal' }, { storedPageNumberingHold: true }), 0).operation;
  const plain = ps.plan(rawStep({ format: 'decimal' }), 0).operation;
  const s = ps.classify(primary(undefined), marked); // NO internalGate at all
  assert.equal(s.state, 'SATISFIED'); assert.equal(s.evidence.proof, 'stored-before-package-holds-every-requested-pageNumbering-field');
  assert.equal(ps.classify(primary(undefined), plain).state, 'APPLY');
});

test('classify: a mixed op is never granted SATISFIED even if the internal flag were (incorrectly) forced true -- the single-field guard, not just the marker', () => {
  const mixed = ps.plan(rawStep({ format: 'decimal' }, { startPageNumber: 7 }), 0).operation;
  const forced = { ...mixed, storedPageNumberingHolds: true };
  assert.notEqual(ps.classify(primary(undefined), forced).state, 'SATISFIED');
});
