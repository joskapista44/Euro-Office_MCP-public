'use strict';

/**
 * GH #443 U2b (offline): the post-save STORED verify of set_shape_line headEnd/tailEnd. The
 * Bridge /12 handler's own in-session readback-mismatch re-reads the RUNNING session's spPr.ln,
 * not what Document.Save() serialises -- the SAVED package (word/document.xml, a:ln's own
 * a:headEnd/a:tailEnd) is the proof, judged by line-ends-xml.cjs and wired as
 * persistence.lineEndsStored; the receipt readback is the STORED value. The NEG case below
 * ('a sm/lg request stored as med') is the exact LIVE finding this closes: a width/length name
 * never reaching the Bridge handler's w/len contract defaulted silently to "med", and the
 * handler's own receipt still reported APPLIED -- the stored-package verify catches it instead of
 * trusting the engine's in-session claim.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const X = require('../../src/adapters/docx/line-ends-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

// ---- pure XML reading ---------------------------------------------------------------------------

test('storedEndAttrs: type/w/len off a single a:headEnd / a:tailEnd tag; absent -> present:false', () => {
  assert.deepEqual(X.storedEndAttrs('<a:ln><a:headEnd type="triangle" w="sm" len="lg"/></a:ln>', 'headEnd'), { present: true, type: 'triangle', w: 'sm', len: 'lg' });
  assert.deepEqual(X.storedEndAttrs('<a:ln><a:headEnd type="triangle" w="sm" len="lg"/></a:ln>', 'tailEnd'), { present: false });
  assert.deepEqual(X.storedEndAttrs('no end here', 'headEnd'), { present: false });
  assert.deepEqual(X.storedEndAttrs('<a:headEnd type="none"/>', 'headEnd'), { present: true, type: 'none', w: null, len: null });
});

test('storedLineRow: colour + width (the witness this verify must leave untouched) + both ends', () => {
  const row = X.storedLineRow('<wps:wsp><wps:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="c00000"/></a:solidFill><a:headEnd type="arrow" w="med" len="med"/></a:ln></wps:spPr></wps:wsp>');
  assert.equal(row.color, 'C00000'); assert.equal(row.w, '19050'); assert.equal(row.headEnd.type, 'arrow'); assert.equal(row.tailEnd.present, false);
});

test('storedLineRowsByAnchor: every wps:wsp drawing keyed by its PRECEDING text anchor; a drawing with no preceding text is not represented', () => {
  const docXml = '<w:document><w:body>'
    + '<w:p><w:r><w:t>Anchor1</w:t></w:r></w:p>'
    + '<w:p><w:drawing><wps:wsp><wps:spPr><a:ln w="1"><a:headEnd type="triangle" w="med" len="med"/></a:ln></wps:spPr></wps:wsp></w:drawing></w:p>'
    + '<w:p><w:r><w:t>Anchor2</w:t></w:r></w:p>'
    + '<w:p><w:drawing><wps:wsp><wps:spPr><a:ln w="2"/></wps:spPr></wps:wsp></w:drawing></w:p>'
    + '</w:body></w:document>';
  const rows = X.storedLineRowsByAnchor(docXml);
  assert.equal(Object.keys(rows).length, 2);
  assert.equal(rows.Anchor1.headEnd.type, 'triangle');
  assert.equal(rows.Anchor2.headEnd.present, false);
});

// ---- storedLineEndsVerify -------------------------------------------------------------------------

const row = (headEnd, tailEnd, color = 'C00000', w = '19050') => ({ color, w, headEnd, tailEnd });
const end = (type, w, len) => ({ present: true, type, w, len });
const ABSENT = { present: false };

test('VERIFIED: the target row holds the requested type/width/length on each requested end, the other end and the colour/width untouched, every other row unchanged', () => {
  const before = { A: row(ABSENT, ABSENT), B: row(end('diamond', 'med', 'med'), ABSENT) };
  const after = { A: row(end('triangle', 'sm', 'lg'), ABSENT), B: row(end('diamond', 'med', 'med'), ABSENT) };
  const res = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, before, after);
  assert.equal(res.status, 'VERIFIED', JSON.stringify(res));
  assert.deepEqual(res.stored, { headEnd: { type: 'triangle', width: 'sm', length: 'lg' }, tailEnd: null });
});

test('VERIFIED: both ends in one request, independently sized; omitted width/length on a request defaults to med, matching the stored default', () => {
  const after = { A: row(end('oval', 'lg', 'sm'), end('none', null, null)) };
  const res = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'oval', width: 'lg', length: 'sm' }, tailEnd: { type: 'none' } }, { A: row(ABSENT, ABSENT) }, after);
  assert.equal(res.status, 'VERIFIED', JSON.stringify(res));
  const defaulted = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'arrow' } }, { A: row(ABSENT, ABSENT) }, { A: row(end('arrow', 'med', 'med'), ABSENT) });
  assert.equal(defaulted.status, 'VERIFIED');
});

test("NEGATIVE (the LIVE finding this closes): a sm/lg request stored as med/med -- MISMATCH naming 'headEnd', never a success", () => {
  const before = { A: row(ABSENT, ABSENT) };
  const after = { A: row(end('triangle', 'med', 'med'), ABSENT) }; // type landed (same key name both layers), size silently defaulted
  const res = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, before, after);
  assert.equal(res.status, 'MISMATCH');
  assert.equal(res.mismatches.length, 1); assert.equal(res.mismatches[0].part, 'headEnd');
  assert.deepEqual(res.mismatches[0].want, { type: 'triangle', width: 'sm', length: 'lg' });
  assert.deepEqual(res.mismatches[0].have, end('triangle', 'med', 'med'));
});

test("'none': an explicit type=\"none\" OR an absent tag both count as removed; any OTHER stored type never matches a none request", () => {
  const wantNone = { afterParagraph: 'A', headEnd: { type: 'none' } };
  assert.equal(X.storedLineEndsVerify(wantNone, { A: row(end('arrow', 'med', 'med'), ABSENT) }, { A: row(end('none', 'med', 'med'), ABSENT) }).status, 'VERIFIED', 'explicit type=none');
  assert.equal(X.storedLineEndsVerify(wantNone, { A: row(end('arrow', 'med', 'med'), ABSENT) }, { A: row(ABSENT, ABSENT) }).status, 'VERIFIED', 'absent tag also counts as removed');
  assert.equal(X.storedLineEndsVerify(wantNone, { A: row(ABSENT, ABSENT) }, { A: row(end('arrow', 'med', 'med'), ABSENT) }).status, 'MISMATCH', 'the arrowhead is still there');
});

test('MISMATCH: the un-requested end moved (should have stayed byte-identical), the target colour/width moved, or ANOTHER row moved', () => {
  const before = { A: row(end('triangle', 'sm', 'lg'), end('oval', 'med', 'med')), WIT: row(end('diamond', 'lg', 'lg'), ABSENT) };
  const untouchedMoved = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, before, { A: row(end('triangle', 'sm', 'lg'), end('none', null, null)), WIT: before.WIT });
  assert.equal(untouchedMoved.status, 'MISMATCH'); assert.equal(untouchedMoved.mismatches[0].part, 'tailEnd-untouched');
  const colourMoved = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, before, { A: row(end('triangle', 'sm', 'lg'), end('oval', 'med', 'med'), 'FFFFFF'), WIT: before.WIT });
  assert.equal(colourMoved.status, 'MISMATCH'); assert.equal(colourMoved.mismatches[0].part, 'target-colour-or-width');
  const witnessMoved = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, before, { A: row(end('triangle', 'sm', 'lg'), end('oval', 'med', 'med')), WIT: row(end('triangle', 'sm', 'lg'), ABSENT) });
  assert.equal(witnessMoved.status, 'MISMATCH'); assert.equal(witnessMoved.mismatches[0].part, 'other-row:WIT');
  const targetGone = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle' } }, before, { WIT: before.WIT });
  assert.equal(targetGone.status, 'MISMATCH'); assert.equal(targetGone.mismatches[0].part, 'target-row');
  const rowVanished = X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, before, { A: row(end('triangle', 'sm', 'lg'), end('oval', 'med', 'med')) });
  assert.equal(rowVanished.status, 'MISMATCH'); assert.ok(rowVanished.mismatches.some(m => m.part === 'other-row:WIT' && m.have === 'missing'));
});

test('NOT_MEASURED: unreadable before/after rows, never guessed at', () => {
  assert.equal(X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'arrow' } }, null, {}).status, 'NOT_MEASURED');
  assert.equal(X.storedLineEndsVerify({ afterParagraph: 'A', headEnd: { type: 'arrow' } }, {}, null).status, 'NOT_MEASURED');
});

// ---- the wiring: run + apply + readback ---------------------------------------------------------

const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const docOf = rows => `<w:document><w:body>${Object.entries(rows).map(([k, r]) => `<w:p><w:r><w:t>${k}</w:t></w:r></w:p><w:p><w:drawing><wps:wsp><wps:spPr><a:ln w="${r.w}"><a:solidFill><a:srgbClr val="${r.color}"/></a:solidFill>${r.headEnd && r.headEnd.present ? `<a:headEnd type="${r.headEnd.type}"${r.headEnd.w ? ` w="${r.headEnd.w}" len="${r.headEnd.len}"` : ''}/>` : ''}</a:ln></wps:spPr></wps:wsp></w:drawing></w:p>`).join('')}</w:body></w:document>`;
const source = bytes => ({ readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'gone' }) });
const okReceipt = () => ({ ok: true, operations: [{ id: 's0', status: 'APPLIED' }], persistence: { state: 'FORCESAVE_CONFIRMED' } });
const STEP = { intent: 'set_shape_line', selector: { afterParagraph: 'A' }, headEnd: { type: 'triangle', width: 'sm', length: 'lg' } };
const v = { fileId: '7', task: { steps: [STEP] } };
const finalOf = () => ({ execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }] } });
const beforeBytes = pkg(docOf({ A: row(ABSENT, ABSENT), WIT: row(end('diamond', 'lg', 'lg'), ABSENT) }));
const afterGood = pkg(docOf({ A: row(end('triangle', 'sm', 'lg'), ABSENT), WIT: row(end('diamond', 'lg', 'lg'), ABSENT) }));
const afterBad = pkg(docOf({ A: row(end('triangle', 'med', 'med'), ABSENT), WIT: row(end('diamond', 'lg', 'lg'), ABSENT) }));

test('run + apply: the saved package holds the requested type/width/length -> VERIFIED, the receipt stays ok, the readback is { headEnd }, stored-package, never the un-requested tailEnd key', async () => {
  const pv = await D.runLineEndsStoredVerify({ corePropertiesSource: source(afterGood), v, r: okReceipt(), final: finalOf(), prePackageBytes: beforeBytes });
  assert.equal(pv.status, 'VERIFIED', JSON.stringify(pv));
  const r0 = R.applyReadback(okReceipt(), finalOf(), v); assert.equal(r0.operations[0].readbackSource, 'none', 'no live extractor: set_shape_line never had one');
  const r = R.applyStoredReadback(D.applyLineEndsStoredVerify(r0, pv));
  assert.equal(r.ok, true); assert.equal(r.persistence.lineEndsStored.status, 'VERIFIED');
  assert.deepEqual(r.operations[0].readback, { headEnd: { type: 'triangle', width: 'sm', length: 'lg' } });
  assert.equal(r.operations[0].readbackSource, 'stored-package');
  assert.equal('tailEnd' in r.operations[0].readback, false, 'tailEnd was never requested by this step, so it never appears in the readback');
});

test('NEGATIVE (the LIVE finding, wired): the saved package shows med/med instead of sm/lg -> MISMATCH, ok:false, code LINE_ENDS_NOT_STORED, never a silent success', async () => {
  const pv = await D.runLineEndsStoredVerify({ corePropertiesSource: source(afterBad), v, r: okReceipt(), final: finalOf(), prePackageBytes: beforeBytes });
  assert.equal(pv.status, 'MISMATCH');
  const r = D.applyLineEndsStoredVerify(okReceipt(), pv);
  assert.equal(r.ok, false); assert.equal(r.code, 'LINE_ENDS_NOT_STORED'); assert.equal(W.WRITE_ERRORS.LINE_ENDS_NOT_STORED, 'LINE_ENDS_NOT_STORED');
  assert.match(r.reason, /headEnd/);
});

test('NOT_MEASURED paths flip ok with the named twin code; nothing to verify -> null (the receipt is untouched)', async () => {
  const base = { v, r: okReceipt(), final: finalOf(), prePackageBytes: beforeBytes };
  const a = await D.runLineEndsStoredVerify({ ...base, corePropertiesSource: null }); assert.equal(a.failureReason, 'no-broker-package-source');
  const b = await D.runLineEndsStoredVerify({ ...base, corePropertiesSource: source(afterGood), prePackageBytes: null }); assert.equal(b.failureReason, 'no-before-package');
  const c = await D.runLineEndsStoredVerify({ ...base, corePropertiesSource: source(null) }); assert.equal(c.status, 'NOT_MEASURED');
  const r = D.applyLineEndsStoredVerify(okReceipt(), a); assert.equal(r.ok, false); assert.equal(r.code, 'LINE_ENDS_VERIFY_NOT_MEASURED');
  assert.equal(await D.runLineEndsStoredVerify({ ...base, corePropertiesSource: source(afterGood), r: { ok: true, persistence: { state: 'NOT_SAVED' } } }), null, 'not saved: nothing to verify');
  assert.equal(await D.runLineEndsStoredVerify({ ...base, corePropertiesSource: source(afterGood), final: { execution: { appliedOperations: [{ operationId: 's0', status: 'SATISFIED' }] } } }), null, 'a step that was not APPLIED');
  const noAnchor = await D.runLineEndsStoredVerify({ ...base, corePropertiesSource: source(afterGood), v: { fileId: '7', task: { steps: [{ ...STEP, selector: {} }] } } });
  assert.equal(noAnchor.status, 'NOT_MEASURED'); assert.equal(noAnchor.failureReason, 'target-anchor-unknown');
  const okR = okReceipt(); assert.equal(D.applyLineEndsStoredVerify(okR, null), okR);
});

test('several line-ends steps in one task: NOT_MEASURED by name, never guessed at', async () => {
  const twoSteps = { fileId: '7', task: { steps: [STEP, { ...STEP, id: 's1', selector: { afterParagraph: 'WIT' }, headEnd: { type: 'diamond' } }] } };
  const twoFinal = { execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }, { operationId: 's1', status: 'APPLIED' }] } };
  const pv = await D.runLineEndsStoredVerify({ corePropertiesSource: source(afterGood), v: twoSteps, r: okReceipt(), final: twoFinal, prePackageBytes: beforeBytes });
  assert.equal(pv.status, 'NOT_MEASURED'); assert.match(pv.failureReason, /several-line-ends-steps-in-one-task/);
});
