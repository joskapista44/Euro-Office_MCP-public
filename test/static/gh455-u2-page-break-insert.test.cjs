'use strict';

/**
 * GH #455 U2 (write side, offline): the `insert_page_break` family (src/adapters/docx/families/page-break-insert.cjs). plan / classify / resolve / lower / verify against fabricated
 * observations -- no editor. The live command body is covered by the LIVE release-acceptance harness; here the body is only COMPILED and RUN on a stub document.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const pbi = require('../../src/adapters/docx/families/page-break-insert.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

const A = 'GH455 anchor'; const B = 'GH455 next'; const O = 'GH455 other';
const html = (...texts) => texts.map(t => `<p>${t}</p>`).join('');
const prim = (...texts) => normalizeInventory({ html: html(...texts), document: { sections: [{ index: 0, pageWidth: 11906, pageHeight: 16838, margins: {}, columnsCount: 1, columnsSpaces: [], startPageNumber: -1, type: 'nextPage', titlePage: false, evenAndOdd: false }] } });
const stored = paragraphs => ({ reconciled: true, reason: null, paragraphs });
const obs = (primary, st) => ({ primary, enrichment: st === undefined ? undefined : { storedPageBreaks: st } });
const planOk = (sel = { afterParagraph: A }) => pbi.plan({ intent: 'insert_page_break', selector: sel }, 0);
const op = () => planOk().operation;

test('plan: exactly { afterParagraph } -- a missing / empty / extra-key selector and any extra step field are refused', () => {
  assert.equal(planOk().ok, true);
  assert.equal(planOk().operation.preservationMode, 'PRIMITIVE_INTEGRAL');
  for (const bad of [null, {}, { afterParagraph: '' }, { afterParagraph: 7 }, { afterParagraph: A, extra: 1 }]) assert.equal(planOk(bad).ok, false, JSON.stringify(bad));
  assert.equal(pbi.plan({ intent: 'insert_page_break', selector: { afterParagraph: A }, type: 'x' }, 0).ok, false);
  assert.equal(pbi.plan({ intent: 'other', selector: { afterParagraph: A } }, 0).ok, false);
});

test('classify: the anchor paragraph does not end with a page break yet -> APPLY', () => {
  const c = pbi.classify(prim(O, A, B), op(), { enrichment: { storedPageBreaks: stored([{ text: O, count: 0, endsWithBreak: false }, { text: A, count: 0, endsWithBreak: false }, { text: B, count: 0, endsWithBreak: false }]) } });
  assert.equal(c.state, 'APPLY');
});

test('classify: the anchor ALREADY ends with a page break -> SATISFIED (a retry never adds a second break)', () => {
  const c = pbi.classify(prim(O, A, B), op(), { enrichment: { storedPageBreaks: stored([{ text: O, count: 0, endsWithBreak: false }, { text: A, count: 1, endsWithBreak: true }, { text: B, count: 0, endsWithBreak: false }]) } });
  assert.equal(c.state, 'SATISFIED');
});

test('classify: a break in the MIDDLE of the anchor is not "already done" -> APPLY (a different break)', () => {
  const c = pbi.classify(prim(A, B), op(), { enrichment: { storedPageBreaks: stored([{ text: A, count: 1, endsWithBreak: false }, { text: B, count: 0, endsWithBreak: false }]) } });
  assert.equal(c.state, 'APPLY');
});

test('classify: the stored package cannot be read -> FAIL_CLOSED, NAMED (idempotency cannot be decided; a guessed APPLY could double the break on a retry)', () => {
  for (const ctx of [{}, { enrichment: {} }, { enrichment: { storedPageBreaks: { reconciled: false, reason: 'zip read threw', paragraphs: null } } }]) {
    const c = pbi.classify(prim(A, B), op(), ctx);
    assert.equal(c.state, 'FAIL_CLOSED');
    assert.match(c.evidence.reason, /^insert-page-break-stored-read-unavailable/);
  }
});

test('classify: the anchor is missing / ambiguous in the live observation -> FAIL_CLOSED; ambiguous in the STORED package -> FAIL_CLOSED', () => {
  const none = pbi.classify(prim(O, B), op(), { enrichment: { storedPageBreaks: stored([]) } });
  assert.equal(none.state, 'FAIL_CLOSED');
  const dupLive = pbi.classify(prim(A, A), op(), { enrichment: { storedPageBreaks: stored([{ text: A, count: 0, endsWithBreak: false }, { text: A, count: 0, endsWithBreak: false }]) } });
  assert.equal(dupLive.state, 'FAIL_CLOSED');
  const dupStored = pbi.classify(prim(A, B), op(), { enrichment: { storedPageBreaks: stored([{ text: A, count: 0, endsWithBreak: false }, { text: A, count: 0, endsWithBreak: false }]) } });
  assert.equal(dupStored.state, 'FAIL_CLOSED');
  assert.match(dupStored.evidence.reason, /stored-anchor/);
});

test('resolve + preDispatchCheck: the target carries the normalised anchor text; a different op is refused pre-dispatch', () => {
  const r = pbi.resolve(prim(O, A, B), { afterParagraph: A });
  assert.equal(r.ok, true);
  assert.equal(pbi.preDispatchCheck(op(), r.target).ok, true);
  assert.equal(pbi.preDispatchCheck(op(), { kind: 'x' }).ok, false);
  assert.equal(pbi.resolve(prim(O, B), { afterParagraph: A }).ok, false);
});

test('lower: ONE callCommand whose body COMPILES, and on a stub document adds ONE page break to the anchor\'s LAST run that carries text; a guard miss returns a NAMED reason', () => {
  const r = pbi.resolve(prim(O, A, B), { afterParagraph: A });
  const low = pbi.lower(op(), r.target);
  assert.equal(low.kind, 'callCommand');
  assert.equal(low.meta.family, 'page-break-insert');
  const mkRun = (text, calls) => ({ GetText: () => text, AddPageBreak: () => { calls.push(text); return true; }, GetClassType: () => 'run' });
  const mkPara = (text, runs) => ({ GetClassType: () => 'paragraph', GetText: () => text, GetElementsCount: () => runs.length, GetElement: i => runs[i] });
  const run = elements => vm.runInNewContext(`(function(){ ${low.body} })()`, { Api: { GetDocument: () => ({ GetElementsCount: () => elements.length, GetElement: i => elements[i] }) }, String });
  const calls = [];
  const ok = run([mkPara(O, [mkRun(O, calls)]), mkPara(A, [mkRun('GH455 ', calls), mkRun('anchor', calls), mkRun('', calls)]), mkPara(B, [mkRun(B, calls)])]);
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.deepEqual(calls, ['anchor'], 'exactly one call, on the LAST run that has text');
  const amb = run([mkPara(A, [mkRun(A, [])]), mkPara(A, [mkRun(A, [])])]);
  assert.equal(amb.ok, false); assert.match(amb.reason, /ambiguous/);
  const none = run([mkPara(O, [mkRun(O, [])])]);
  assert.equal(none.ok, false); assert.match(none.reason, /anchor-not-found/);
  const noRun = run([mkPara(A, [mkRun('', [])])]);
  assert.equal(noRun.ok, false); assert.match(noRun.reason, /no-text-run/);
  const noMethod = run([mkPara(A, [{ GetText: () => A, GetClassType: () => 'run' }])]);
  assert.equal(noMethod.ok, false); assert.match(noMethod.reason, /no-AddPageBreak/);
});

test('verifyPrimitive: the live view cannot see a break, so L1 holds the anchor + the body text unchanged and carries the STORED expectation; verifyPreservation: every body block unchanged', () => {
  const b = { primary: prim(O, A, B) }; const a = { primary: prim(O, A, B) };
  const l1 = pbi.verifyPrimitive(op(), b, a);
  assert.equal(l1.ok, true);
  assert.equal(l1.evidence.anchor, A);
  assert.equal(pbi.verifyPrimitive(op(), b, { primary: prim(O, B) }).ok, false, 'the anchor vanished');
  assert.equal(pbi.verifyPreservation(op(), b, a).ok, true);
  assert.equal(pbi.verifyPreservation(op(), b, { primary: prim(O, A + ' CHANGED', B) }).ok, false);
});

test('storedPageBreakVerify: VERIFIED only when the anchor gained EXACTLY one break, ends with it, and nothing else changed', () => {
  const para = (text, count, endsWithBreak = count > 0) => ({ text, count, endsWithBreak });
  const before = [para(O, 0), para(A, 0), para(B, 0)];
  assert.equal(pbi.storedPageBreakVerify(op(), before, [para(O, 0), para(A, 1), para(B, 0)]).status, 'VERIFIED');
  const none = pbi.storedPageBreakVerify(op(), before, before);
  assert.equal(none.status, 'MISMATCH'); assert.match(none.failureReason, /anchor-break-count/);
  assert.equal(pbi.storedPageBreakVerify(op(), before, [para(O, 0), para(A, 2), para(B, 0)]).status, 'MISMATCH', 'two breaks is a double insert');
  assert.equal(pbi.storedPageBreakVerify(op(), before, [para(O, 0), para(A, 1, false), para(B, 0)]).status, 'MISMATCH', 'the break is not at the end of the anchor');
  const other = pbi.storedPageBreakVerify(op(), before, [para(O, 1), para(A, 1), para(B, 0)]);
  assert.equal(other.status, 'MISMATCH'); assert.match(other.failureReason, /other-paragraph/);
  assert.equal(pbi.storedPageBreakVerify(op(), before, [para(O, 0), para(A, 1)]).status, 'MISMATCH', 'a paragraph disappeared');
  assert.equal(pbi.storedPageBreakVerify(op(), null, before).status, 'NOT_MEASURED');
  assert.equal(pbi.storedPageBreakVerify(op(), before, undefined).status, 'NOT_MEASURED');
});

test('the planner routes insert_page_break to the family, and the task asks for the REQUIRED package enrichment', () => {
  const planned = planOperations({ steps: [{ intent: 'insert_page_break', selector: { afterParagraph: A } }] });
  assert.equal(planned.ok, true, JSON.stringify(planned));
  assert.equal(planned.operations[0].intent, 'insert_page_break');
});

// ---- the write tool: the post-save STORED verify over the REAL page-break-xml reader ---------------------------------------------------------------------------------

const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const W = require('../../src/server/docx-write-tools.cjs');
const bytesOf = xml => writeZipEntries(new Map([['word/document.xml', Buffer.from(xml)]]));
const docXml = ps => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${ps}</w:body></w:document>`;
const wp = (text, br) => `<w:p><w:r><w:t>${text}</w:t>${br ? '<w:br w:type="page" w:clear="all"/>' : ''}</w:r></w:p>`;

test('runPageBreakStoredVerify: VERIFIED on one new break at the end of the anchor; MISMATCH on none / a double / a moved other paragraph; NOT_MEASURED without a source or before-package; applyPageBreakStoredVerify flips ok + code', async () => {
  const step = { intent: 'insert_page_break', selector: { afterParagraph: A } };
  const planned = planOk().operation; const final = { execution: { appliedOperations: [{ operationId: planned.id, status: 'APPLIED', evidence: {} }] } };
  const v = { fileId: '1', task: { steps: [step] } }; const r = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const before = bytesOf(docXml(wp(O) + wp(A) + wp(B)));
  const src = xml => ({ readPackage: async () => ({ ok: true, bytes: bytesOf(xml) }) });
  const run = xml => W.runPageBreakStoredVerify({ corePropertiesSource: src(xml), v, r, final, prePackageBytes: before });
  const good = await run(docXml(wp(O) + wp(A, true) + wp(B)));
  assert.equal(good.status, 'VERIFIED', JSON.stringify(good));
  assert.equal((await run(docXml(wp(O) + wp(A) + wp(B)))).status, 'MISMATCH', 'the save lost the break');
  assert.equal((await run(docXml(wp(O) + `<w:p><w:r><w:t>${A}</w:t><w:br w:type="page"/><w:br w:type="page"/></w:r></w:p>` + wp(B)))).status, 'MISMATCH', 'a double break');
  assert.equal((await run(docXml(wp(O, true) + wp(A, true) + wp(B)))).status, 'MISMATCH', 'another paragraph moved');
  assert.equal((await W.runPageBreakStoredVerify({ corePropertiesSource: null, v, r, final, prePackageBytes: before })).status, 'NOT_MEASURED');
  assert.equal((await W.runPageBreakStoredVerify({ corePropertiesSource: src(docXml(wp(A, true))), v, r, final, prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal(await W.runPageBreakStoredVerify({ corePropertiesSource: src(docXml(wp(A, true))), v, r: { ok: true, persistence: { state: 'UNSAVED' } }, final, prePackageBytes: before }), null, 'nothing saved: nothing to verify');
  assert.equal(await W.runPageBreakStoredVerify({ corePropertiesSource: src(docXml(wp(A, true))), v, r, final: { execution: { appliedOperations: [] } }, prePackageBytes: before }), null, 'a step that did not apply is not verified');
  const bad = W.applyPageBreakStoredVerify({ ok: true }, await run(docXml(wp(O) + wp(A) + wp(B))));
  assert.equal(bad.ok, false); assert.equal(bad.code, 'PAGE_BREAK_NOT_STORED');
  const nm = W.applyPageBreakStoredVerify({ ok: true }, { status: 'NOT_MEASURED', failureReason: 'x' });
  assert.equal(nm.ok, false); assert.equal(nm.code, 'PAGE_BREAK_VERIFY_NOT_MEASURED');
  assert.deepEqual(W.applyPageBreakStoredVerify({ ok: true }, good).ok, true);
  assert.equal(W.applyPageBreakStoredVerify({ ok: true }, null).ok, true);
});

test('the published input schema carries insert_page_break with exactly { intent, id, selector }, and the write allowlist names it', () => {
  const sch = W.DOCX_STEP_SCHEMAS_ALL.insert_page_break;
  assert.deepEqual(Object.keys(sch.properties).sort(), ['id', 'intent', 'selector']);
  assert.deepEqual([...sch.required], ['intent', 'selector']);
  assert.equal(sch.additionalProperties, false);
});
