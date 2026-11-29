'use strict';

/**
 * GH #426 U1: offline-only checks on
 * test/live/docx-gh426-image-wrap-distances-noproof-alttext.live.cjs -- the file itself needs a
 * real DS session and is NOT run here. The mandatory lesson from GH #385/.../#427 (RE-STATED
 * explicitly by this card): every round this harness builds is syntactically sound and its
 * stored-XML extraction is proven on synthetic fixtures, offline, before any LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh426-image-wrap-distances-noproof-alttext.live.cjs';
const skip = needsPrivate('test/live/docx-gh426-image-wrap-distances-noproof-alttext.live.cjs');

function anchorXml({ hostText, behindDoc, distT, distB, distL, distR, wrapTag, hOffset, vOffset, descr, title }) {
  const wrap = wrapTag ? `<wp:${wrapTag}/>` : '<wp:wrapNone/>';
  const behind = behindDoc === undefined ? '' : ` behindDoc="${behindDoc}"`;
  const dist = [distT, distB, distL, distR].every(v => v !== undefined)
    ? ` distT="${distT}" distB="${distB}" distL="${distL}" distR="${distR}"` : '';
  const docPr = `<wp:docPr${descr !== undefined ? ` descr="${descr}"` : ''}${title !== undefined ? ` title="${title}"` : ''}/>`;
  return `<w:body><w:p><w:r><w:t>${hostText}</w:t></w:r><w:r><w:drawing><wp:anchor${behind}${dist}>`
    + `<wp:positionH relativeFrom="column"><wp:posOffset>${hOffset}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${vOffset}</wp:posOffset></wp:positionV>`
    + `${wrap}${docPr}<a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p></w:body>`;
}

function inlineXml(hostText) {
  return `<w:body><w:p><w:r><w:t>${hostText}</w:t></w:r><w:r><w:drawing><wp:inline><wp:docPr/>`
    + `<a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>`;
}

test('setupBody / distanceGetterAndEnumerationBody / distJsonProbeBody / rewrapBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.distanceGetterAndEnumerationBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.distJsonProbeBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.rewrapBody()}})`));
});

test('distJsonProbeBody locates P_DIST_HOST, calls ToJSON(false, false), and scans the parsed keys for /dist/i -- never a guessed field name', { skip }, () => {
  const h = require(HARNESS);
  const body = h.distJsonProbeBody();
  assert.ok(body.includes(JSON.stringify(h.P_DIST_HOST)), 'must locate the SAME non-default host the getter probe uses');
  assert.match(body, /\.ToJSON\(false, false\)/);
  assert.match(body, /\/dist\/i/);
  assert.ok(!body.includes('j.distT') && !body.includes('j.distB') && !body.includes('j.distL') && !body.includes('j.distR'), 'must scan by pattern, never access the guessed field names directly');
});

test('setupBody builds a plain inline host for the U3 inline->tight product-path leg', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.ok(body.includes(JSON.stringify(h.P_INLINE_TO_TIGHT_HOST)));
  assert.match(body, /AddDrawing\(inlineToTightImg\)/);
});

test('setupBody builds EACH of the five wrap-type targets with its OWN distinct non-default position and distances, plus the distance-getter host and the alt-text host', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /SetWrappingStyle\('square'\)/);
  assert.match(body, /SetHorPosition\(/);
  assert.match(body, /SetVerPosition\(/);
  for (const host of [h.P_DIST_HOST, h.P_ALTTITLE_HOST, h.P_WRAP_TIGHT_HOST, h.P_WRAP_THROUGH_HOST, h.P_WRAP_TOPBOTTOM_HOST, h.P_WRAP_BEHIND_HOST, h.P_WRAP_INFRONT_HOST, h.P_WITNESS_HOST]) {
    assert.ok(body.includes(JSON.stringify(host)), `host "${host}" must appear in setupBody`);
  }
  for (const name of h.DIST_CANDIDATES_SETTER) assert.ok(body.includes(name), `distance setter candidate "${name}" must appear`);
  for (const name of h.ALTTEXT_SETTER_CANDIDATES) assert.ok(body.includes(name), `alt-text setter candidate "${name}" must appear`);
  for (const name of h.TITLE_SETTER_CANDIDATES) assert.ok(body.includes(name), `title setter candidate "${name}" must appear`);
});

test('distanceGetterAndEnumerationBody tries every targeted GETTER candidate AND enumerates both instance-own and prototype-own property names (the GH #406/#407 enumeration-defect fix)', { skip }, () => {
  const h = require(HARNESS);
  const body = h.distanceGetterAndEnumerationBody();
  for (const name of h.DIST_CANDIDATES_GETTER) assert.ok(body.includes(name), `getter candidate "${name}" must appear`);
  assert.match(body, /Object\.getOwnPropertyNames\(n\)/);
  assert.match(body, /ownNames\(dist\)/);
  assert.match(body, /ownNames\(Object\.getPrototypeOf\(dist\)\)/);
  assert.match(body, /ownNames\(Object\.getPrototypeOf\(Object\.getPrototypeOf\(dist\)\)/);
  assert.match(body, /\/dist\/i/);
  assert.match(body, /\/descri\/i/);
});

test('rewrapBody calls SetWrappingStyle DIRECTLY on the engine for each of the five non-square wrap types, locating each image by its OWN host paragraph text', { skip }, () => {
  const h = require(HARNESS);
  const body = h.rewrapBody();
  for (const [host, wrap] of [[h.P_WRAP_TIGHT_HOST, 'tight'], [h.P_WRAP_THROUGH_HOST, 'through'], [h.P_WRAP_TOPBOTTOM_HOST, 'topAndBottom'], [h.P_WRAP_BEHIND_HOST, 'behind'], [h.P_WRAP_INFRONT_HOST, 'inFront']]) {
    assert.ok(body.includes(JSON.stringify(host)), `host "${host}" must appear`);
    assert.ok(body.includes(`'${wrap}'`), `wrap value "${wrap}" must appear`);
  }
  assert.match(body, /SetWrappingStyle\(wrapVal\)/);
  assert.ok(!body.includes('createDocxWriteTool'), 'rewrapBody must never go through the product write tool');
});

test('storedImagesIn: extracts anchor placement/distances/wrap/docPr from a floating image, and inline/anchored flags from an inline one, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = anchorXml({ hostText: 'FLOAT_HOST', behindDoc: '0', distT: '50000', distB: '60000', distL: '70000', distR: '80000', wrapTag: 'wrapTight', hOffset: '100000', vOffset: '200000', descr: 'd', title: 't' });
  const rows = h.storedImagesIn(xml);
  assert.equal(rows.length, 1);
  const r = rows[0];
  assert.equal(r.hostText, 'FLOAT_HOST');
  assert.equal(r.inline, false);
  assert.equal(r.anchored, true);
  assert.equal(r.behindDoc, '0');
  assert.equal(r.distT, '50000'); assert.equal(r.distB, '60000'); assert.equal(r.distL, '70000'); assert.equal(r.distR, '80000');
  assert.equal(r.wrap, 'wrapTight');
  assert.deepEqual(r.posH, { relativeFrom: 'column', posOffset: '100000' });
  assert.deepEqual(r.posV, { relativeFrom: 'paragraph', posOffset: '200000' });
  assert.equal(r.descr, 'd'); assert.equal(r.title, 't');

  const inlineRows = h.storedImagesIn(inlineXml('INLINE_HOST'));
  assert.equal(inlineRows.length, 1);
  assert.equal(inlineRows[0].inline, true);
  assert.equal(inlineRows[0].anchored, false);
  assert.equal(inlineRows[0].distT, null);
  assert.equal(inlineRows[0].wrap, null);

  // NEG. KONTROLL: no <pic:pic> at all (a shape/chart drawing) -> never matched as an image.
  const shapeXml = '<w:body><w:p><w:r><w:t>SHAPE_HOST</w:t></w:r><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>';
  assert.deepEqual(h.storedImagesIn(shapeXml), []);
  // NEG. KONTROLL: no <w:p> at all -> empty array, never a throw.
  assert.deepEqual(h.storedImagesIn('<w:body></w:body>'), []);
});

test('storedImagesIn: "behind" and "inFront" both carry wrapNone (no wrap element) and are distinguished ONLY by behindDoc', { skip }, () => {
  const h = require(HARNESS);
  const behindXml = anchorXml({ hostText: 'BEHIND_HOST', behindDoc: '1', hOffset: '0', vOffset: '0', wrapTag: null });
  const inFrontXml = anchorXml({ hostText: 'INFRONT_HOST', behindDoc: '0', hOffset: '0', vOffset: '0', wrapTag: null });
  const behindRow = h.storedImagesIn(behindXml)[0];
  const inFrontRow = h.storedImagesIn(inFrontXml)[0];
  assert.equal(behindRow.wrap, 'wrapNone');
  assert.equal(inFrontRow.wrap, 'wrapNone');
  assert.equal(behindRow.behindDoc, '1');
  assert.equal(inFrontRow.behindDoc, '0');
});

test('findImageByHost: locates a row by its own host-paragraph text, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const rows = h.storedImagesIn(anchorXml({ hostText: 'A', hOffset: '0', vOffset: '0', wrapTag: 'wrapSquare' }));
  assert.ok(h.findImageByHost(rows, 'A'));
  assert.equal(h.findImageByHost(rows, 'nonexistent'), null);
});

/**
 * roundOutcomeFailures() checks ok:false/found:false AND receipt.ok===false (independent of code/
 * stage, the GH #427 v4 fix applied here from the start), POZ+NEG on every axis.
 */
test('roundOutcomeFailures flags ok:false/found:false AND receipt.ok===false / REFUSED_SHAPE / PRE_DISPATCH, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  const failedReceipt = { ok: false, code: 'SOMETHING_ELSE' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: failedReceipt }), [failedReceipt]);
  const refusedReceipt = { ok: false, code: 'REFUSED_SHAPE', stage: 'PRE_DISPATCH' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: refusedReceipt }), [refusedReceipt]);
  const cleanReceipt = { ok: true, code: 'OK', stage: 'RUNTIME' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: cleanReceipt }), []);
});

test('every fixture label/text constant and candidate list entry is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const hostKeys = ['P_DIST_HOST', 'P_ALTTITLE_HOST', 'P_WRAP_TIGHT_HOST', 'P_WRAP_THROUGH_HOST',
    'P_WRAP_TOPBOTTOM_HOST', 'P_WRAP_BEHIND_HOST', 'P_WRAP_INFRONT_HOST', 'P_WITNESS_HOST', 'P_INLINE_TO_TIGHT_HOST'];
  const values = hostKeys.map(k => h[k]);
  for (const [i, k] of hostKeys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every host label must be distinct');

  const candidateLists = [h.DIST_CANDIDATES_SETTER, h.DIST_CANDIDATES_GETTER, h.ALTTEXT_SETTER_CANDIDATES, h.TITLE_SETTER_CANDIDATES];
  for (const list of candidateLists) {
    assert.ok(Array.isArray(list) && list.length > 0);
    assert.equal(new Set(list).size, list.length, 'every candidate list must have distinct entries');
  }
});
