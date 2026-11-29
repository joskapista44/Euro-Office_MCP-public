'use strict';

/**
 * GH #393 U2 (an internal branch): offline-only checks
 * on test/live/docx-gh393-track-changes-read-product.live.cjs -- the file itself needs a real DS
 * session and is NOT run here. Following the mandatory lesson from GH #385 (maintainer/
 * euro-mcp-gh385-docx-table-cell-appearance-20261109, three LIVE-only failures -- a bare-text
 * selector where the schema requires a wrapped form, and a multi-step task where the intent is
 * SOLO_INTENTS-only): every round step the harness builds is sent through the product's OWN
 * pre-dispatch validation here, offline, before any LIVE run -- never assumed correct from reading
 * the family source alone.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh393-track-changes-read-product.live.cjs';
const skip = needsPrivate('test/live/docx-gh393-track-changes-read-product.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody is syntactically well-formed for both trackMode values (vm.Script, the raw Builder SETUP string)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody('off')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody('on')}})`));
});

// ---- U2 v3 (the v2 LIVE review): the global SetTrackRevisions call embeds
// EXACTLY the requested regime -- the v2 bug was hardcoding `true` here regardless of trackMode,
// so SETUP could never exercise 'off' at all.
test('setupBody embeds the requested trackMode\'s SetTrackRevisions call, not a fixed value (RED: a hardcoded true fails the off case)', { skip }, () => {
  const h = require(HARNESS);
  const off = h.setupBody('off');
  const on = h.setupBody('on');
  assert.match(off, /doc\.SetTrackRevisions\(false\)/);
  assert.doesNotMatch(off, /doc\.SetTrackRevisions\(true\)/, 'RED CONTROL: the v2 bug -- a hardcoded true -- must not survive in the off case');
  assert.match(on, /doc\.SetTrackRevisions\(true\)/);
  assert.doesNotMatch(on, /doc\.SetTrackRevisions\(false\)/);
});

test('parseTrackMode: only the exact, case-insensitive literal "on" means on -- everything else is off', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.parseTrackMode('on'), 'on');
  assert.equal(h.parseTrackMode('ON'), 'on');
  assert.equal(h.parseTrackMode(' On '), 'on');
  assert.equal(h.parseTrackMode('off'), 'off');
  assert.equal(h.parseTrackMode(''), 'off');
  assert.equal(h.parseTrackMode(undefined), 'off');
  assert.equal(h.parseTrackMode('onn'), 'off', 'NEG. KONTROLL: a near-miss typo must not be read as on');
});

test('storedParagraphTrackInfo: w:ins / w:del (<w:delText>, NOT <w:t>) / w:rPrChange / w:pPrChange, each read correctly from synthetic OOXML', { skip }, () => {
  const h = require(HARNESS);
  const insPara = '<w:p><w:r><w:t>before </w:t></w:r><w:ins w:id="1" w:author="ReviewerA" w:date="2026-11-09T00:00:00Z"><w:r><w:t>tracked-added</w:t></w:r></w:ins></w:p>';
  const ii = h.storedParagraphTrackInfo(insPara);
  assert.equal(ii.hasIns, true);
  assert.equal(ii.hasDel, false);
  assert.deepEqual(ii.insAuthors, ['ReviewerA']);
  assert.equal(ii.visibleText, 'before tracked-added'); // <w:t> inside <w:ins> is STILL <w:t> -- it is visible/inserted text, not deleted text.

  // the OOXML discipline this harness relies on: deleted text lives in <w:delText>, NEVER <w:t> --
  // a reader that only matched <w:t> would report the deleted word as simply ABSENT, not deleted.
  const delPara = '<w:p><w:r><w:t>keep </w:t></w:r><w:del w:id="2" w:author="ReviewerA" w:date="2026-11-09T00:00:00Z"><w:r><w:delText>DELETEME</w:delText></w:r></w:del><w:r><w:t> end</w:t></w:r></w:p>';
  const di = h.storedParagraphTrackInfo(delPara);
  assert.equal(di.hasDel, true);
  assert.equal(di.hasIns, false);
  assert.deepEqual(di.delAuthors, ['ReviewerA']);
  assert.equal(di.visibleText, 'keep end'); // the deleted word is NOT in the visible channel (norm() collapses the double space left by its removal)
  assert.equal(di.deletedText, 'DELETEME'); // it IS in the deleted channel
  assert.equal(di.visibleText.includes('DELETEME'), false); // NEG. KONTROLL: the two channels never mix

  const fmtPara = '<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="3" w:author="ReviewerA" w:date="2026-11-09T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>formatted</w:t></w:r></w:p>';
  const fi = h.storedParagraphTrackInfo(fmtPara);
  assert.equal(fi.hasRPrChange, true);
  assert.equal(fi.hasIns, false);
  assert.equal(fi.hasDel, false);

  const plainPara = '<w:p><w:r><w:t>plain, untracked</w:t></w:r></w:p>';
  const pi = h.storedParagraphTrackInfo(plainPara);
  assert.equal(pi.hasIns, false, 'NEG. KONTROLL: a plain paragraph must not read as tracked');
  assert.equal(pi.hasDel, false);
  assert.equal(pi.hasRPrChange, false);
  assert.equal(pi.hasPPrChange, false);
});

test('storedParagraphs / findStoredParaByPrefix: a text-based lookup across several paragraphs, in document order', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:document><w:body>'
    + '<w:p><w:r><w:t>GH393OUTSIDE marker</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>GH393PLAIN control text</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>GH393INS base text</w:t></w:r><w:ins w:id="1" w:author="ReviewerA"><w:r><w:t> tracked-added</w:t></w:r></w:ins></w:p>'
    + '</w:body></w:document>';
  const paras = h.storedParagraphs(xml);
  assert.equal(paras.length, 3);
  const ins = h.findStoredParaByPrefix(paras, 'GH393INS');
  assert.ok(ins);
  assert.equal(ins.hasIns, true);
  assert.equal(h.findStoredParaByPrefix(paras, 'NOT PRESENT ANYWHERE'), undefined);
});

test('productBlocks: a plain field-select over a read_text-shaped result, paragraphs only', { skip }, () => {
  const h = require(HARNESS);
  const result = { blocks: [{ kind: 'paragraph', text: 'GH393PLAIN control text', fingerprint: 'f1' }, { kind: 'heading', level: 1, text: 'A heading' }, { kind: 'paragraph', text: 'GH393INS base text tracked-added', fingerprint: 'f2' }] };
  const blocks = h.productBlocks(result);
  assert.equal(blocks.length, 2); // the heading is excluded
  assert.equal(h.findProductByPrefix(blocks, 'GH393INS').text, 'GH393INS base text tracked-added');
  assert.equal(h.productBlocks(null), null);
  assert.equal(h.productBlocks({ blocks: 'not-an-array' }), null);
});

/**
 * The mandatory lesson from GH #385: every round step is sent through the product's OWN
 * pre-dispatch validation (docx-write-tools.cjs's validateWriteRequest), offline, with a throwing
 * driver as the discriminator. GREEN on the harness's own step-builders; RED controls reproduce
 * plausible wrong shapes for each of the three intents and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['delete_paragraph', [h.deleteStep(h.P_DEL_BASE, h.P_INS_BASE.slice(0, 40), h.P_FMT_BASE.slice(0, 40))]],
    ['rewrite_paragraph', [h.rewriteStep(h.P_INS_BASE, 'GH393INS REWRITTEN')]],
    ['format_text', [h.formatStep(h.P_FMT_BASE, { italic: true })]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same three intents are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // delete_paragraph without before/after (DELETE_SELECTOR's own description: both REQUIRED on the text branch).
  const noNeighbours = await validationStage([{ intent: 'delete_paragraph', selector: { text: h.P_DEL_BASE } }]);
  assert.equal(noNeighbours.stage, 'PRE_DISPATCH');
  // rewrite_paragraph with the selector as a bare string instead of { text }.
  const bareSelector = await validationStage([{ intent: 'rewrite_paragraph', selector: h.P_INS_BASE, text: 'x' }]);
  assert.equal(bareSelector.stage, 'PRE_DISPATCH');
  // format_text without the required `format` field.
  const noFormat = await validationStage([{ intent: 'format_text', selector: { text: h.P_FMT_BASE } }]);
  assert.equal(noFormat.stage, 'PRE_DISPATCH');
  // delete_paragraph is a SOLO_INTENTS member -- two steps in one task must still be refused (the exact GH #385 class of bug).
  const twoSolo = await validationStage([
    { intent: 'delete_paragraph', selector: { text: h.P_DEL_BASE, before: 'x', after: 'y' } },
    { intent: 'delete_paragraph', selector: { text: h.P_FMT_BASE, before: 'y', after: 'z' } },
  ]);
  assert.equal(twoSolo.stage, 'PRE_DISPATCH');
  assert.equal(twoSolo.code, 'REFUSED_SHAPE');
});

// ---- U2 v2 (review, two kept intents): offline tests for the new helpers, before any LIVE run

test('l4VariantISetupBody / l4VariantIISetupBody are syntactically well-formed for both trackMode values (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.l4VariantISetupBody('off')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.l4VariantISetupBody('on')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.l4VariantIISetupBody('off')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.l4VariantIISetupBody('on')}})`));
});

// U2 v3 (the v2 LIVE review): v2 hardcoded SetTrackRevisions(true) in BOTH L4 variant SETUPs too, so
// L4 never ran under 'off' -- same discriminator as the main setupBody() test above.
test('l4VariantISetupBody / l4VariantIISetupBody embed the requested trackMode, not a fixed value', { skip }, () => {
  const h = require(HARNESS);
  for (const fn of [h.l4VariantISetupBody, h.l4VariantIISetupBody]) {
    const off = fn('off');
    const on = fn('on');
    assert.match(off, /doc\.SetTrackRevisions\(false\)/);
    assert.doesNotMatch(off, /doc\.SetTrackRevisions\(true\)/, 'RED CONTROL: the v2 bug -- a hardcoded true -- must not survive in the off case');
    assert.match(on, /doc\.SetTrackRevisions\(true\)/);
    assert.doesNotMatch(on, /doc\.SetTrackRevisions\(false\)/);
  }
});

test('ROUND_TRACKMODE / L4 variant step shapes pass the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['ROUND_TRACKMODE rewrite_paragraph on P_PLAIN', [h.rewriteStep(h.P_PLAIN_BASE, 'GH393PLAIN REWRITTEN UNDER TRACK MODE')]],
    ['L4 variant (i) format_text', [h.formatStep(h.P_FMT_BASE, { italic: true })]],
    ['L4 variant (ii) rewrite then format (two separate calls)', [h.rewriteStep(h.P_INS_BASE, 'GH393INS REWRITTEN')]],
    ['L4 variant (ii), second call', [h.formatStep(h.P_FMT_BASE, { italic: true })]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('reviewReportCounts: per-author Type counts + TextAdd/TextRem Value collection, from a synthetic GetReviewReport() shape', { skip }, () => {
  const h = require(HARNESS);
  const report = {
    ReviewerA: [
      { Type: 'TextAdd', Value: ' tracked-added', Date: '2026-11-09T00:00:00Z', ReviewedElement: 1 },
      { Type: 'TextRem', Value: 'DELETEME', Date: '2026-11-09T00:00:00Z', ReviewedElement: 2 },
      { Type: 'TextPr', Date: '2026-11-09T00:00:00Z', ReviewedElement: 3 },
    ],
    ReviewerB: [
      { Type: 'TextAdd', Value: ' extra', Date: '2026-11-09T00:00:00Z', ReviewedElement: 4 },
    ],
  };
  const counts = h.reviewReportCounts(report);
  assert.deepEqual(counts.ReviewerA.counts, { TextAdd: 1, TextRem: 1, TextPr: 1, ParaPr: 0, ParaAdd: 0, ParaRem: 0, RowsAdd: 0, RowsRem: 0, TablePr: 0, Unknown: 0 });
  assert.deepEqual(counts.ReviewerA.values, { TextAdd: [' tracked-added'], TextRem: ['DELETEME'] });
  assert.deepEqual(counts.ReviewerB.counts.TextAdd, 1);
  assert.equal(h.reviewReportCounts(null), null);
  // NEG. KONTROLL: an unrecognised Type falls into Unknown, never silently dropped.
  const withUnknown = h.reviewReportCounts({ X: [{ Type: 'RowsAdd', ReviewedElement: 1 }, { Type: 'TotallyMadeUp' }] });
  assert.equal(withUnknown.X.counts.RowsAdd, 1);
  assert.equal(withUnknown.X.counts.Unknown, 1);
});

test('reviewReportTotals: sums every author -- the document-wide total compared against the stored side', { skip }, () => {
  const h = require(HARNESS);
  const counts = h.reviewReportCounts({
    ReviewerA: [{ Type: 'TextAdd' }, { Type: 'TextPr' }],
    ReviewerB: [{ Type: 'TextAdd' }, { Type: 'TextRem' }],
  });
  const totals = h.reviewReportTotals(counts);
  assert.equal(totals.TextAdd, 2);
  assert.equal(totals.TextRem, 1);
  assert.equal(totals.TextPr, 1);
  assert.equal(totals.ParaPr, 0);
  // NEG. KONTROLL: a null byAuthor (the report call itself failed) must not throw, returns all-zero counts.
  const allZero = h.reviewReportTotals(null);
  assert.ok(Object.values(allZero).every(v => v === 0));
});

test('reviewReportCompare: presence-level agreement/mismatch between GetReviewReport() and the stored OOXML aggregate', { skip }, () => {
  const h = require(HARNESS);
  const agreeing = { ReviewerA: [{ Type: 'TextAdd', Value: 'x' }] };
  const storedAgree = [h.storedParagraphTrackInfo('<w:p><w:ins w:id="1" w:author="ReviewerA"><w:r><w:t>x</w:t></w:r></w:ins></w:p>')];
  const okCmp = h.reviewReportCompare(agreeing, storedAgree);
  assert.equal(okCmp.mismatch, false);
  assert.equal(okCmp.totals.TextAdd, 1);
  assert.equal(okCmp.stored.hasInsCount, 1);

  // MISMATCH, by construction: the report says a TextAdd happened, but NO paragraph in the stored
  // side carries a w:ins -- exactly the disagreement the U2 review point 1 says must be reported, never reconciled.
  const storedDisagree = [h.storedParagraphTrackInfo('<w:p><w:r><w:t>plain, untracked</w:t></w:r></w:p>')];
  const mismatchCmp = h.reviewReportCompare(agreeing, storedDisagree);
  assert.equal(mismatchCmp.mismatch, true);
  assert.equal(mismatchCmp.mismatchDetail.textAdd_vs_hasIns, true);
  assert.equal(mismatchCmp.mismatchDetail.textRem_vs_hasDel, false, 'only the disagreeing axis is flagged, not every axis');
});
