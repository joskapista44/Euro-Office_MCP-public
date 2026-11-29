'use strict';

/**
 * GH #397 U2: offline-only checks on test/live/docx-gh397-toc-field-inventory.live.cjs -- the
 * file itself needs a real DS session and is NOT run here. Following the mandatory lesson from
 * GH #385/#393/#394/#395/#396: every round step the harness builds is sent through the product's
 * OWN pre-dispatch validation here, offline, before any LIVE run -- never assumed correct from
 * reading the family source alone.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh397-toc-field-inventory.live.cjs';
const skip = needsPrivate('test/live/docx-gh397-toc-field-inventory.live.cjs');

/** Same discriminator the #385/#393/#394/#395/#396 harness family established: a shape REFUSED
 * pre-dispatch never reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID
 * step advances to 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / rawContentControlsBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.rawContentControlsBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

test('setupBody builds the headings BEFORE the TOC, never the v1 order (RED: the TOC indexing nothing)', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  // v2 (reviewer's v1 LIVE lelet): in v1 the TOC was built FIRST, before any heading existed --
  // its own "There are no headings in the document" placeholder proved it. This locks the fix in:
  // every heading push must appear in the source BEFORE the AddTableOfContents call.
  const tocIndex = body.indexOf('AddTableOfContents');
  assert.ok(tocIndex > 0, 'AddTableOfContents must be present');
  for (const marker of ['h1.AddText', 'h2.AddText', 'h3.AddText']) {
    const idx = body.indexOf(marker);
    assert.ok(idx > -1, `${marker} must be present`);
    assert.ok(idx < tocIndex, `${marker} must come BEFORE AddTableOfContents -- RED: v1's order`);
  }
});

test('sdtBlockInfo: the docPartObj marker (the TOC wrapper\'s own sdtPr type), POZ+NEG on synthetic fixtures', { skip }, () => {
  const h = require(HARNESS);
  const tocLike = '<w:sdt><w:sdtPr><w:tag w:val="T1"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:t>toc entry</w:t></w:r></w:p></w:sdtContent></w:sdt>';
  const info = h.sdtBlockInfo(tocLike);
  assert.equal(info.hasDocPartObj, true);
  assert.equal(info.visibleText, 'toc entry');
  const plain = '<w:sdt><w:sdtPr><w:tag w:val="T2"/></w:sdtPr><w:sdtContent><w:r><w:t>plain</w:t></w:r></w:sdtContent></w:sdt>';
  assert.equal(h.sdtBlockInfo(plain).hasDocPartObj, false, 'NEG. KONTROLL: no docPartObj element -> false, never guessed');
});

test('fieldMarkersIn: fldSimple/fldChar/instrText counted and extracted, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:document><w:body>'
    + '<w:p><w:r><w:fldSimple w:instr="PAGE \\* MERGEFORMAT"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:r></w:p>'
    + '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE \\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2026-11-10</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    + '</w:body></w:document>';
  const m = h.fieldMarkersIn(xml);
  assert.equal(m.fldSimpleCount, 1);
  assert.deepEqual(m.fldSimpleInstrs, ['PAGE \\* MERGEFORMAT']);
  assert.equal(m.fldCharCount, 3);
  assert.deepEqual(m.fldCharTypes, ['begin', 'separate', 'end']);
  assert.equal(m.instrTextCount, 1);
  assert.match(m.instrTexts[0], /DATE/);
  // NEG. KONTROLL: no field markers at all -> all zero, never a throw.
  const noFields = h.fieldMarkersIn('<w:document><w:body><w:p><w:r><w:t>plain text</w:t></w:r></w:p></w:body></w:document>');
  assert.equal(noFields.fldSimpleCount, 0);
  assert.equal(noFields.fldCharCount, 0);
  assert.equal(noFields.instrTextCount, 0);
  // and an empty/absent xml must not throw either.
  assert.equal(h.fieldMarkersIn('').fldCharCount, 0);
  assert.equal(h.fieldMarkersIn(undefined).fldCharCount, 0);
});

test('productBlocks: paragraphs only, carries the raw `inline` type-marker array through untouched', { skip }, () => {
  const h = require(HARNESS);
  const result = {
    blocks: [
      { kind: 'paragraph', text: 'GH397PAGE host: ', inline: ['pgNum'] },
      { kind: 'paragraph', text: 'GH397DATE host: 2026-11-10', inline: ['fldChar', 'instrText'] },
      { kind: 'paragraph', text: 'plain paragraph, no field', inline: [] },
      { kind: 'heading', level: 1, text: 'a heading' },
    ],
  };
  const blocks = h.productBlocks(result);
  assert.equal(blocks.length, 3); // the heading is excluded
  const pagef = h.findProductByPrefix(blocks, 'GH397PAGE');
  assert.deepEqual(pagef.inline, ['pgNum']);
  const datef = h.findProductByPrefix(blocks, 'GH397DATE');
  assert.deepEqual(datef.inline, ['fldChar', 'instrText']);
  // NEG. KONTROLL: a block with no `inline` property at all -> null, never guessed into [].
  const noInline = h.productBlocks({ blocks: [{ kind: 'paragraph', text: 'x' }] });
  assert.equal(noInline[0].inline, null);
  assert.equal(h.productBlocks(null), null);
  assert.equal(h.productBlocks({ blocks: 'not-an-array' }), null);
});

/**
 * The mandatory lesson from GH #385/#393/#394/#395/#396: every round step is sent through the
 * product's OWN pre-dispatch validation here, offline, with a throwing driver as the
 * discriminator. GREEN on the harness's own step-builders; RED controls reproduce plausible wrong
 * shapes and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['rewrite_paragraph (pageref host)', [h.rewriteStep(h.P_PAGEREF_HOST_LABEL, 'GH397PAGEREF REWRITTEN')]],
    ['format_text (date host)', [h.formatStep(h.P_DATE_HOST_LABEL, { italic: true })]],
    ['delete_paragraph (fieldlink host)', [h.deleteStep(h.P_FIELDLINK_HOST_LABEL, h.P_PAGEREF_HOST_LABEL.slice(0, 20), h.P_WITNESS_HOST_LABEL.slice(0, 20))]],
    ['rewrite_paragraph (heading)', [h.rewriteStep(h.P_H1_TEXT, 'GH397 Heading One EDITED')]],
    ['delete_paragraph (RED CONTROL selector)', [h.deleteStep('ZZZ-GH397-text-that-cannot-exist-anywhere-ZZZ', 'x', 'y')]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same three intents are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  const noNeighbours = await validationStage([{ intent: 'delete_paragraph', selector: { text: 'x' } }]);
  assert.equal(noNeighbours.stage, 'PRE_DISPATCH');
  const bareSelector = await validationStage([{ intent: 'rewrite_paragraph', selector: h.P_PAGEREF_HOST_LABEL, text: 'x' }]);
  assert.equal(bareSelector.stage, 'PRE_DISPATCH');
  const noFormat = await validationStage([{ intent: 'format_text', selector: { text: 'x' } }]);
  assert.equal(noFormat.stage, 'PRE_DISPATCH');
  // delete_paragraph is a SOLO_INTENTS member -- two steps in one task must still be refused.
  const twoSolo = await validationStage([
    h.deleteStep(h.P_FIELDLINK_HOST_LABEL, 'x', 'y'),
    h.deleteStep(h.P_PAGEREF_HOST_LABEL, 'y', 'z'),
  ]);
  assert.equal(twoSolo.stage, 'PRE_DISPATCH');
  assert.equal(twoSolo.code, 'REFUSED_SHAPE');
});
