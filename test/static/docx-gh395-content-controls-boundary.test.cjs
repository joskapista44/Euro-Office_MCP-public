'use strict';

/**
 * GH #395 U2: offline-only checks on test/live/docx-gh395-content-controls-boundary.live.cjs --
 * the file itself needs a real DS session and is NOT run here. Following the mandatory lesson
 * from GH #385/#393/#394: every round step the harness builds is sent through the product's OWN
 * pre-dispatch validation here, offline, before any LIVE run -- never assumed correct from reading
 * the family source alone.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh395-content-controls-boundary.live.cjs';
const skip = needsPrivate('test/live/docx-gh395-content-controls-boundary.live.cjs');

/** Same discriminator the #385/#393/#394 harness family established: a shape REFUSED
 * pre-dispatch never reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID
 * step advances to 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / rawContentControlsBody / setupBodyPlainOnly / setupBodyTwin are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.rawContentControlsBody()}})`));
  // v2 ISOLATION fixtures (prior card review's v1 LIVE lelet)
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBodyPlainOnly()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBodyTwin()}})`));
});

test('allSdtBlocks is depth-aware: a nested <w:sdt> does not truncate its parent block (RED: a naive non-greedy regex does)', { skip }, () => {
  const h = require(HARNESS);
  const nested = '<w:sdt><w:sdtPr><w:tag w:val="OUTER"/></w:sdtPr><w:sdtContent>'
    + '<w:p><w:r><w:t>outer text </w:t></w:r>'
    + '<w:sdt><w:sdtPr><w:tag w:val="INNER"/></w:sdtPr><w:sdtContent><w:r><w:t>inner text</w:t></w:r></w:sdtContent></w:sdt>'
    + '</w:p></w:sdtContent></w:sdt>';
  const blocks = h.allSdtBlocks(nested);
  assert.equal(blocks.length, 2, 'both the outer and the inner block must be found as their OWN entries');
  const infos = blocks.map(h.sdtBlockInfo);
  const outer = infos.find(i => i.tag === 'OUTER');
  const inner = infos.find(i => i.tag === 'INNER');
  assert.ok(outer, 'the outer block must be found');
  assert.ok(inner, 'the inner block must be found');
  // RED CONTROL, demonstrated directly: the naive pattern a non-depth-aware reader would use
  // stops at the FIRST </w:sdt> it sees -- which is the INNER block's own close, not the outer's.
  // The truncated span happens to still CONTAIN "inner text" here (it is nested strictly before
  // the cut point), but the match ENDS too early: it does not reach the outer's own closing
  // </w:sdtContent></w:sdt>, so a global scan over a REAL document would resume matching from
  // right after the inner's close -- treating the outer's dangling closing tags as unattached and
  // misaligning every subsequent sibling match. allSdtBlocks is depth-aware and does not have this
  // failure mode: its outer span reaches the TRUE end of the string (the whole `nested` fixture
  // here is exactly the outer block, with nothing before or after it).
  const naiveOuterMatch = nested.match(/<w:sdt\b[^>]*>[\s\S]*?<\/w:sdt>/)[0];
  assert.notEqual(naiveOuterMatch, nested, 'the RED CONTROL: the naive pattern stops at the INNER close, short of the full outer span');
  assert.ok(naiveOuterMatch.length < nested.length, 'the naive match is truncated');
  assert.equal(outer.visibleText, 'outer text inner text', 'the DEPTH-AWARE outer block spans the WHOLE outer block -- its own text plus the nested inner text, concatenated in document order');
  assert.equal(inner.visibleText, 'inner text');
});

test('sdtBlockInfo: tag/alias/lock/type markers read correctly from synthetic w:sdtPr, never guessed when absent', { skip }, () => {
  const h = require(HARNESS);
  const plain = '<w:sdt><w:sdtPr><w:tag w:val="T1"/><w:alias w:val="A1"/><w:lock w:val="sdtLocked"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>plain value</w:t></w:r></w:sdtContent></w:sdt>';
  const pi = h.sdtBlockInfo(plain);
  assert.equal(pi.tag, 'T1');
  assert.equal(pi.alias, 'A1');
  assert.equal(pi.lock, 'sdtLocked');
  assert.equal(pi.hasPlainText, true);
  assert.equal(pi.hasDropDownList, false);
  assert.equal(pi.hasCheckBox, false);
  assert.equal(pi.isRichText, false, 'a w:text-typed control is NOT rich-text');
  assert.equal(pi.visibleText, 'plain value');

  const dropdown = '<w:sdt><w:sdtPr><w:tag w:val="T2"/><w:dropDownList><w:listItem w:displayText="Alpha" w:value="alpha"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t>Alpha</w:t></w:r></w:sdtContent></w:sdt>';
  const di = h.sdtBlockInfo(dropdown);
  assert.equal(di.hasDropDownList, true);
  assert.equal(di.hasPlainText, false);
  assert.equal(di.isRichText, false, 'a dropdown-typed control is NOT rich-text');
  assert.equal(di.lock, null, 'NEG. KONTROLL: no w:lock element -> null, never guessed');
  assert.equal(di.alias, null, 'NEG. KONTROLL: no w:alias element -> null');

  // v2 (prior card review's v1 LIVE lelet): the engine's own checkbox control emits <w14:checkbox>
  // (w14 namespace, lowercase), NOT <w:checkBox> -- both forms must be recognized.
  const checkboxW14 = '<w:sdt><w:sdtPr><w:tag w:val="T3"/><w14:checkbox><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☒</w:t></w:r></w:sdtContent></w:sdt>';
  const cb14 = h.sdtBlockInfo(checkboxW14);
  assert.equal(cb14.hasCheckBox, true, 'the w14:checkbox form must be recognized, not just w:checkBox');
  assert.equal(cb14.isRichText, false, 'a checkbox-typed control is NOT rich-text');
  const checkboxLegacyW = '<w:sdt><w:sdtPr><w:tag w:val="T4"/><w:checkBox/></w:sdtPr><w:sdtContent><w:r><w:t>X</w:t></w:r></w:sdtContent></w:sdt>';
  assert.equal(h.sdtBlockInfo(checkboxLegacyW).hasCheckBox, true, 'the legacy w:checkBox form must still be recognized (NEG. KONTROLL on the fix: it must not have narrowed the old match)');

  // v2: a control with NONE of the typed markers (the REAL shape Api.CreateInlineLvlSdt()+AddText()
  // produces) is rich-text -- this is the positive case the v1 SETUP_GATE got wrong.
  const richText = '<w:sdt><w:sdtPr><w:tag w:val="T5"/><w:alias w:val="A5"/></w:sdtPr><w:sdtContent><w:r><w:t>rich value</w:t></w:r></w:sdtContent></w:sdt>';
  const ri = h.sdtBlockInfo(richText);
  assert.equal(ri.hasPlainText, false);
  assert.equal(ri.hasDropDownList, false);
  assert.equal(ri.hasCheckBox, false);
  assert.equal(ri.isRichText, true, 'no typed marker at all -> rich-text');

  const noSdtPr = '<w:sdt><w:sdtContent><w:r><w:t>no properties block</w:t></w:r></w:sdtContent></w:sdt>';
  const ni = h.sdtBlockInfo(noSdtPr);
  assert.equal(ni.tag, null);
  assert.equal(ni.hasCheckBox, false);
  assert.equal(ni.isRichText, true, 'no w:sdtPr at all -> also rich-text (no typed marker present)');
  assert.equal(ni.visibleText, 'no properties block');
});

test('storedSdtInfos / findSdtByPrefix: a text-based lookup across several sdt blocks, in document order', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:document><w:body>'
    + '<w:p><w:r><w:t>GH395OUTSIDE marker</w:t></w:r></w:p>'
    + '<w:p><w:sdt><w:sdtPr><w:tag w:val="GH395PLAIN_TAG"/></w:sdtPr><w:sdtContent><w:r><w:t>GH395PLAIN control text in own sdt</w:t></w:r></w:sdtContent></w:sdt></w:p>'
    + '</w:body></w:document>';
  const infos = h.storedSdtInfos(xml);
  assert.equal(infos.length, 1);
  const found = h.findSdtByPrefix(infos, 'GH395PLAIN');
  assert.ok(found);
  assert.equal(found.tag, 'GH395PLAIN_TAG');
  assert.equal(h.findSdtByPrefix(infos, 'NOT PRESENT ANYWHERE'), undefined);
});

test('productBlocks: a plain field-select over a read_text-shaped result, paragraphs only', { skip }, () => {
  const h = require(HARNESS);
  const result = { blocks: [{ kind: 'paragraph', text: 'GH395PLAIN control text in own sdt', fingerprint: 'f1' }, { kind: 'heading', level: 1, text: 'A heading' }] };
  const blocks = h.productBlocks(result);
  assert.equal(blocks.length, 1); // the heading is excluded
  assert.equal(h.findProductByPrefix(blocks, 'GH395PLAIN').text, 'GH395PLAIN control text in own sdt');
  assert.equal(h.productBlocks(null), null);
  assert.equal(h.productBlocks({ blocks: 'not-an-array' }), null);
});

/**
 * The mandatory lesson from GH #385/#393/#394: every round step is sent through the product's
 * OWN pre-dispatch validation here, offline, with a throwing driver as the discriminator. GREEN
 * on the harness's own step-builders; RED controls reproduce plausible wrong shapes and must
 * still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['rewrite_paragraph (plain host)', [h.rewriteStep(h.P_PLAIN_BASE, 'GH395PLAIN REWRITTEN')]],
    ['format_text (dropdown host)', [h.formatStep('Alpha', { italic: true })]],
    ['delete_paragraph (checkbox host)', [h.deleteStep('some checkbox host text', h.P_PLAIN_BASE.slice(0, 30), h.P_LOCKED_BASE.slice(0, 30))]],
    ['rewrite_paragraph (locked host)', [h.rewriteStep(h.P_LOCKED_BASE, 'GH395LOCKED REWRITTEN')]],
    ['delete_paragraph (RED CONTROL selector)', [h.deleteStep('ZZZ-GH395-text-that-cannot-exist-anywhere-ZZZ', 'x', 'y')]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same three intents are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // delete_paragraph without before/after (DELETE_SELECTOR's own description: both REQUIRED on the text branch).
  const noNeighbours = await validationStage([{ intent: 'delete_paragraph', selector: { text: 'x' } }]);
  assert.equal(noNeighbours.stage, 'PRE_DISPATCH');
  // rewrite_paragraph with the selector as a bare string instead of { text }.
  const bareSelector = await validationStage([{ intent: 'rewrite_paragraph', selector: h.P_PLAIN_BASE, text: 'x' }]);
  assert.equal(bareSelector.stage, 'PRE_DISPATCH');
  // format_text without the required `format` field.
  const noFormat = await validationStage([{ intent: 'format_text', selector: { text: 'Alpha' } }]);
  assert.equal(noFormat.stage, 'PRE_DISPATCH');
  // delete_paragraph is a SOLO_INTENTS member -- two steps in one task must still be refused.
  const twoSolo = await validationStage([
    h.deleteStep(h.P_PLAIN_BASE, 'x', 'y'),
    h.deleteStep(h.P_LOCKED_BASE, 'y', 'z'),
  ]);
  assert.equal(twoSolo.stage, 'PRE_DISPATCH');
  assert.equal(twoSolo.code, 'REFUSED_SHAPE');
});
