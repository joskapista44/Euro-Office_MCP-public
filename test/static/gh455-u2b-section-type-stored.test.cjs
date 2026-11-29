'use strict';

/**
 * GH #455 U2b (offline): the STORED half of set_page_setup `type` -- the section-type-xml.cjs reader, the family's storedSectionTypeVerify judge, the write tool's post-save verify wiring
 * (runSectionTypeStoredVerify / applySectionTypeStoredVerify) and the published input schema. What the real editor stores is proven by the LIVE harness (test/live/docx-gh455-u3-*).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { storedSectionTypes } = require('../../src/adapters/docx/section-type-xml.cjs');
const ps = require('../../src/adapters/docx/families/page-setup.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const W = require('../../src/server/docx-write-tools.cjs');

const sp = type => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`;
const P = (text, sect) => `<w:p>${sect ? `<w:pPr>${sect}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const doc = (a, b, c) => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${P('s')}${P('P1', sp(a))}${P('m')}${P('P2', sp(b))}${P('e')}${sp(c)}</w:body></w:document>`;
const typesOf = xml => storedSectionTypes(xml).sections.map(q => q.type);

// ---- the reader ---------------------------------------------------------------------------------

test('reader: the n-th sectPr is the n-th section (paragraph-level ones in order, the body-level one LAST); an absent w:type is the format default nextPage', () => {
  assert.deepEqual(typesOf(doc(null, 'continuous', 'oddPage')), ['nextPage', 'continuous', 'oddPage']);
  assert.deepEqual(typesOf(doc('evenPage', 'evenPage', null)), ['evenPage', 'evenPage', 'nextPage']);
});

test('reader: a tracked sectPrChange (a nested OLD sectPr) is cut out and never counts as a section; a self-closing sectPr and an unreadable part are handled', () => {
  const tracked = `<w:document><w:body>${P('a', `<w:sectPr><w:type w:val="continuous"/><w:sectPrChange w:id="1"><w:sectPr><w:type w:val="oddPage"/></w:sectPr></w:sectPrChange></w:sectPr>`)}${sp('evenPage')}</w:body></w:document>`;
  assert.deepEqual(typesOf(tracked), ['continuous', 'evenPage']);
  assert.deepEqual(typesOf('<w:document><w:body><w:p><w:pPr><w:sectPr/></w:pPr></w:p></w:body></w:document>'), ['nextPage']);
  assert.equal(storedSectionTypes('').sections, null); assert.equal(storedSectionTypes(null).sections, null);
});

// ---- the family's judge ------------------------------------------------------------------------

const op = (index = 1, of = 3, type = 'continuous') => ps.plan({ intent: 'set_page_setup', section: { index, of }, type }, 0).operation;

test('storedSectionTypeVerify: VERIFIED only when the addressed section holds exactly the requested type, every other keeps its own, the count is unchanged', () => {
  const before = ['nextPage', 'evenPage', 'oddPage'];
  assert.equal(ps.storedSectionTypeVerify(op(), before, ['nextPage', 'continuous', 'oddPage']).status, 'VERIFIED');
  const lost = ps.storedSectionTypeVerify(op(), before, before);
  assert.equal(lost.status, 'MISMATCH'); assert.equal(lost.mismatches[0].part, 'section[1].type');
  const elsewhere = ps.storedSectionTypeVerify(op(), before, ['continuous', 'evenPage', 'oddPage']);
  assert.equal(elsewhere.status, 'MISMATCH'); assert.ok(elsewhere.mismatches.some(m => /section\[0\]/.test(m.part)), 'landed on the WRONG section');
  assert.equal(ps.storedSectionTypeVerify(op(), before, ['nextPage', 'continuous', 'continuous']).status, 'MISMATCH', 'collateral on another section');
  assert.equal(ps.storedSectionTypeVerify(op(), before, ['nextPage', 'continuous']).status, 'MISMATCH', 'a section disappeared');
  assert.equal(ps.storedSectionTypeVerify(op(), null, before).status, 'NOT_MEASURED');
  assert.equal(ps.storedSectionTypeVerify(op(), before, undefined).status, 'NOT_MEASURED');
  assert.equal(ps.storedSectionTypeVerify(op(1, 4), before, before).status, 'NOT_MEASURED', 'the stored count differs from the request descriptor');
  assert.equal(ps.storedSectionTypeVerify(ps.plan({ intent: 'set_page_setup', section: { index: 0, of: 3 }, startPageNumber: 2 }, 0).operation, before, before).status, 'NOT_MEASURED', 'a step without a type request');
});

// ---- the write tool: the post-save STORED verify over the REAL reader -----------------------------

const bytesOf = xml => writeZipEntries(new Map([['word/document.xml', Buffer.from(xml)]]));

test('runSectionTypeStoredVerify: VERIFIED on the requested type on the requested section; MISMATCH on none / the wrong section / collateral; NOT_MEASURED without a source or before-package; apply flips ok + code', async () => {
  const step = { intent: 'set_page_setup', section: { index: 1, of: 3 }, type: 'continuous' };
  const planned = ps.plan(step, 0).operation; const final = { execution: { appliedOperations: [{ operationId: planned.id, status: 'APPLIED', evidence: {} }] } };
  const v = { fileId: '1', task: { steps: [step] } }; const r = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const before = bytesOf(doc(null, 'evenPage', 'oddPage'));
  const src = xml => ({ readPackage: async () => ({ ok: true, bytes: bytesOf(xml) }) });
  const run = xml => W.runSectionTypeStoredVerify({ corePropertiesSource: src(xml), v, r, final, prePackageBytes: before });
  const good = await run(doc(null, 'continuous', 'oddPage'));
  assert.equal(good.status, 'VERIFIED', JSON.stringify(good));
  assert.equal((await run(doc(null, 'evenPage', 'oddPage'))).status, 'MISMATCH', 'the save lost the type');
  assert.equal((await run(doc('continuous', 'evenPage', 'oddPage'))).status, 'MISMATCH', 'it landed on the wrong section');
  assert.equal((await run(doc(null, 'continuous', 'evenPage'))).status, 'MISMATCH', 'another section moved');
  assert.equal((await W.runSectionTypeStoredVerify({ corePropertiesSource: null, v, r, final, prePackageBytes: before })).status, 'NOT_MEASURED');
  assert.equal((await W.runSectionTypeStoredVerify({ corePropertiesSource: src(doc(null, 'continuous', 'oddPage')), v, r, final, prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal(await W.runSectionTypeStoredVerify({ corePropertiesSource: src(doc(null, 'continuous', 'oddPage')), v, r: { ok: true, persistence: { state: 'UNSAVED' } }, final, prePackageBytes: before }), null, 'nothing saved: nothing to verify');
  assert.equal(await W.runSectionTypeStoredVerify({ corePropertiesSource: src(doc(null, 'continuous', 'oddPage')), v, r, final: { execution: { appliedOperations: [] } }, prePackageBytes: before }), null, 'a step that did not apply is not verified');
  assert.equal(await W.runSectionTypeStoredVerify({ corePropertiesSource: src(doc(null, 'continuous', 'oddPage')), v: { fileId: '1', task: { steps: [{ ...step, type: undefined, startPageNumber: 2 }] } }, r, final, prePackageBytes: before }), null, 'a step without a type request is not this verify');
  const bad = W.applySectionTypeStoredVerify({ ok: true }, await run(doc(null, 'evenPage', 'oddPage')));
  assert.equal(bad.ok, false); assert.equal(bad.code, 'SECTION_TYPE_NOT_STORED');
  const nm = W.applySectionTypeStoredVerify({ ok: true }, { status: 'NOT_MEASURED', failureReason: 'x' });
  assert.equal(nm.ok, false); assert.equal(nm.code, 'SECTION_TYPE_VERIFY_NOT_MEASURED');
  assert.equal(W.applySectionTypeStoredVerify({ ok: true }, good).ok, true);
  assert.equal(W.applySectionTypeStoredVerify({ ok: true }, null).ok, true);
});

// ---- the published input schema --------------------------------------------------------------------

test('the published schema carries set_page_setup `type` as the four-value enum, and a step with ONLY a type is accepted while an empty step is refused with the field named', () => {
  const sch = W.DOCX_STEP_SCHEMAS_ALL.set_page_setup;
  assert.deepEqual([...sch.properties.type.enum], ['nextPage', 'evenPage', 'oddPage', 'continuous']);
  assert.equal(sch.additionalProperties, false);
  const ok = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'set_page_setup', section: { index: 1, of: 3 }, type: 'continuous' }] } });
  assert.equal(ok.ok, true, JSON.stringify(ok));
  const none = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'set_page_setup', section: { index: 1, of: 3 } }] } });
  assert.equal(none.ok, false); assert.match(JSON.stringify(none), /at least one of size, margins, columns, startPageNumber, type/);
  const bad = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'set_page_setup', section: { index: 1, of: 3 }, type: 'zzz' }] } });
  assert.equal(bad.ok, false);
});
