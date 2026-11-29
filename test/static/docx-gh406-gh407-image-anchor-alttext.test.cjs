'use strict';

/**
 * GH #406 (floating image anchor/position properties) + GH #407 (image alt-text/title) U2:
 * offline-only checks on test/live/docx-gh406-gh407-image-anchor-alttext.live.cjs -- the file
 * itself needs a real DS session and is NOT run here. The mandatory lesson from GH #385/#393/#401
 * (RE-STATED by this card): every round step this harness builds is sent through the product's
 * OWN pre-dispatch validation here, offline, before any LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh406-gh407-image-anchor-alttext.live.cjs';
const skip = needsPrivate('test/live/docx-gh406-gh407-image-anchor-alttext.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / discoveryBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.discoveryBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

test('setupBody uses the CONFIRMED placement sequence (SetWrappingStyle/SetHorPosition/SetVerPosition BEFORE AddDrawing), reused verbatim from image-insert.cjs', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /SetWrappingStyle\('square'\)/);
  assert.match(body, /SetHorPosition\('column', 457200\)/);
  assert.match(body, /SetVerPosition\('paragraph', 228600\)/);
  // the wrapping/position setters must appear BEFORE the floating image's own AddDrawing call.
  const wrapIdx = body.indexOf("SetWrappingStyle('square')");
  const addIdx = body.indexOf('hostFloat.AddDrawing(imgFloat)');
  assert.ok(wrapIdx > -1 && addIdx > -1 && wrapIdx < addIdx, 'SetWrappingStyle must precede hostFloat.AddDrawing');
});

test('setupBody tries the exploratory distance/behindDoc/descr/title candidates each in its own try/catch, never a single assumed call', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /SetDistances/);
  assert.match(body, /SetBehindDoc/);
  assert.match(body, /SetDescription/);
  assert.match(body, /SetTitle/);
  assert.match(body, /no-such-method/);
  for (const val of h.ALTTEXT_CANDIDATES) assert.ok(body.includes(val), `alt-text candidate "${val}" must appear`);
  for (const val of h.TITLE_CANDIDATES) assert.ok(body.includes(val), `title candidate "${val}" must appear`);
});

test('setupBody builds all five host paragraphs with distinct, non-empty text', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  const hosts = [h.P_FLOAT_HOST, h.P_BEHINDDOC_HOST, h.P_ALTTEXT_HOST, h.P_WRAPTARGET_HOST, h.P_WITNESS_HOST];
  for (const host of hosts) assert.ok(body.includes(JSON.stringify(host)), `host text "${host}" must appear in setupBody`);
  assert.equal(new Set(hosts).size, hosts.length, 'every host text must be distinct');
});

test('discoveryBody enumerates off a real ApiDrawing instance, filtering for distance/behindDoc/lock/relative and descr/title/alt-like names', { skip }, () => {
  const h = require(HARNESS);
  const body = h.discoveryBody();
  assert.match(body, /Api\.CreateImage\(/);
  assert.match(body, /getOwnPropertyNames\(Object\.getPrototypeOf\(/);
  assert.match(body, /\/dist\/i/);
  assert.match(body, /\/behind\/i/);
  assert.match(body, /\/lock\/i/);
  assert.match(body, /\/relative\/i/);
  assert.match(body, /\/descri\/i/);
  assert.match(body, /\/title\/i/);
  assert.match(body, /\/alt\/i/);
});

test('storedImagesIn: extracts pic:pic drawings (positionH/V, behindDoc, wrap, docPr descr/title, extent, embed id) + host text, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const anchoredPic = '<w:p><w:r><w:t>host A</w:t></w:r><w:r><w:drawing>'
    + '<wp:anchor behindDoc="1" distT="100000" distB="100000" distL="50000" distR="50000">'
    + '<wp:positionH relativeFrom="column"><wp:posOffset>457200</wp:posOffset></wp:positionH>'
    + '<wp:positionV relativeFrom="paragraph"><wp:posOffset>228600</wp:posOffset></wp:positionV>'
    + '<wp:extent cx="914400" cy="914400"/><wp:wrapSquare/>'
    + '<wp:docPr id="1" name="Picture 1" descr="alt text here" title="title here"/>'
    + '<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>'
    + '</wp:anchor></w:drawing></w:r></w:p>';
  const inlinePic = '<w:p><w:r><w:t>host B</w:t></w:r><w:r><w:drawing>'
    + '<wp:inline><wp:extent cx="457200" cy="457200"/>'
    + '<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId6"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>'
    + '</wp:inline></w:drawing></w:r></w:p>';
  const nonPicShape = '<w:p><w:r><w:t>host C</w:t></w:r><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  const xml = `<w:body>${anchoredPic}${inlinePic}${nonPicShape}</w:body>`;
  const rows = h.storedImagesIn(xml);
  assert.equal(rows.length, 2, 'only the two pic:pic drawings count, not the wps:wsp shape');
  const a = rows.find(r => r.hostText === 'host A');
  assert.ok(a);
  assert.equal(a.anchored, true);
  assert.equal(a.inline, false);
  assert.equal(a.behindDoc, '1');
  assert.equal(a.distT, '100000'); assert.equal(a.distB, '100000'); assert.equal(a.distL, '50000'); assert.equal(a.distR, '50000');
  assert.equal(a.wrap, 'wrapSquare');
  assert.deepEqual(a.posH, { relativeFrom: 'column', align: null, posOffset: '457200' });
  assert.deepEqual(a.posV, { relativeFrom: 'paragraph', align: null, posOffset: '228600' });
  assert.equal(a.descr, 'alt text here');
  assert.equal(a.title, 'title here');
  assert.equal(a.cx, '914400'); assert.equal(a.cy, '914400');
  assert.equal(a.embedId, 'rId5');
  const b = rows.find(r => r.hostText === 'host B');
  assert.ok(b);
  assert.equal(b.inline, true);
  assert.equal(b.anchored, false);
  assert.equal(b.behindDoc, null);
  assert.equal(b.distT, null);
  assert.equal(b.embedId, 'rId6');
  // NEG. KONTROLL: no <w:p> at all -> empty array, never a throw.
  assert.deepEqual(h.storedImagesIn('<w:body></w:body>'), []);
});

test('findImageByHost: locates an image row by its own host text, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const rows = [{ hostText: 'a' }, { hostText: 'b' }];
  assert.equal(h.findImageByHost(rows, 'b'), rows[1]);
  assert.equal(h.findImageByHost(rows, 'nonexistent'), undefined);
});

/**
 * roundOutcomeFailures(): the receipt's OWN code/stage is checked IN ADDITION TO a derived
 * ok/found boolean, per the GH #403 reviewer's own refinement -- applied from the start here.
 */
test('roundOutcomeFailures flags ok:false/found:false AND receipt.code===REFUSED_SHAPE / receipt.stage===PRE_DISPATCH, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  const refusedReceipt = { code: 'REFUSED_SHAPE', stage: 'PRE_DISPATCH' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: refusedReceipt }), [refusedReceipt]);
  const cleanReceipt = { code: 'OK', stage: 'RUNTIME' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: cleanReceipt }), []);
  assert.deepEqual(h.roundOutcomeFailures({ receipt1: cleanReceipt, receipt2: refusedReceipt }), [refusedReceipt]);
});

test('setImageSizeStep / setImageWrapStep / rewriteStep produce the CONFIRMED step shapes', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.setImageSizeStep('x', 100, 200), { intent: 'set_image_size', selector: { paragraph: 'x', ordinal: 1 }, widthEmu: 100, heightEmu: 200 });
  assert.deepEqual(h.setImageWrapStep('x', 'square'), { intent: 'set_image_wrap', selector: { paragraph: 'x', ordinal: 1 }, wrap: 'square' });
  assert.deepEqual(h.rewriteStep('x', 'y'), { intent: 'rewrite_paragraph', selector: { text: 'x' }, text: 'y' });
});

/**
 * The mandatory lesson, applied from the start here: every round step this harness sends to the
 * product passes the product's OWN pre-dispatch validation, offline, GREEN on the harness's own
 * step-builders; RED controls reproduce plausible wrong shapes for each of the three intents used
 * here and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['set_image_size', [h.setImageSizeStep(h.P_FLOAT_HOST, 1828800, 1828800)]],
    ['set_image_wrap', [h.setImageWrapStep(h.P_WRAPTARGET_HOST, 'square')]],
    ['rewrite_paragraph', [h.rewriteStep(h.P_FLOAT_HOST, 'GH406 floating image host REWRITTEN')]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same three intents are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // set_image_size with a non-integer widthEmu.
  const badSize = await validationStage([{ intent: 'set_image_size', selector: { paragraph: h.P_FLOAT_HOST, ordinal: 1 }, widthEmu: 'wide', heightEmu: 1828800 }]);
  assert.equal(badSize.stage, 'PRE_DISPATCH');
  // set_image_wrap with an UNSUPPORTED wrap value. GH #426 U1 LIVE widened the released enum to
  // square/tight/through/topAndBottom/behind/inFront -- 'inline' stays outside it (no supported
  // value ever reverts anchor -> inline).
  const badWrap = await validationStage([{ intent: 'set_image_wrap', selector: { paragraph: h.P_WRAPTARGET_HOST, ordinal: 1 }, wrap: 'inline' }]);
  assert.equal(badWrap.stage, 'PRE_DISPATCH');
  // set_image_size with BOTH index and paragraph selectors (exactly one is required).
  const bothSelectors = await validationStage([{ intent: 'set_image_size', selector: { index: 0, paragraph: h.P_FLOAT_HOST, ordinal: 1 }, widthEmu: 100, heightEmu: 100 }]);
  assert.equal(bothSelectors.stage, 'PRE_DISPATCH');
  // rewrite_paragraph with a bare string selector instead of { text }.
  const bareSelector = await validationStage([{ intent: 'rewrite_paragraph', selector: h.P_FLOAT_HOST, text: 'y' }]);
  assert.equal(bareSelector.stage, 'PRE_DISPATCH');
  // rewrite_paragraph without text at all.
  const noText = await validationStage([{ intent: 'rewrite_paragraph', selector: { text: h.P_FLOAT_HOST } }]);
  assert.equal(noText.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_FLOAT_HOST', 'P_BEHINDDOC_HOST', 'P_ALTTEXT_HOST', 'P_WRAPTARGET_HOST', 'P_WITNESS_HOST'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});
