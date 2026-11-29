'use strict';

/** GH #435 U2 offline: the PURE poppler-output parsers in src/server/pdf-layout.cjs, on the exact output shapes MEASURED by the U0c probe (poppler 26.01.0). No process is spawned. */
const test = require('node:test');
const assert = require('node:assert/strict');
const { parseLayoutStructure, parsePdfinfoPages, frameOf, parsePdffonts, parsePdftohtmlXml } = require('../../src/server/pdf-layout.cjs');

test('parseLayoutStructure: blocks > lines with their boxes and the word COUNT per line (the words themselves come from the adopted parseBboxXml); no <page> is null', () => {
  const xml = '<doc><page width="612" height="792"><flow><block xMin="72" yMin="82" xMax="114" yMax="115"><line xMin="72" yMin="82" xMax="114" yMax="95"><word xMin="72" yMin="82" xMax="114" yMax="95">A</word><word>B</word></line><line xMin="72" yMin="102" xMax="90" yMax="115"><word>C</word></line></block><block xMin="330" yMin="82" xMax="381" yMax="115"><line xMin="330" yMin="82" xMax="381" yMax="95"><word>D</word></line></block></flow></page><page width="612" height="792"></page></doc>';
  const p = parseLayoutStructure(xml);
  assert.equal(p.length, 2);
  assert.deepEqual(p[0].blocks.map(b => b.lines.map(l => l.words)), [[2, 1], [1]]);
  assert.deepEqual([p[0].blocks[0].xMin, p[0].blocks[0].lines[1].yMax], [72, 115]);
  assert.deepEqual(p[1].blocks, [], 'a page with no text has no blocks');
  assert.equal(parseLayoutStructure('nothing'), null); assert.equal(parseLayoutStructure(undefined), null);
});

test('parsePdfinfoPages: the multi-page `Page N rot|MediaBox|CropBox` lines; the page-size line is ignored (it is the CROP size); a key not printed stays null', () => {
  const t = 'Pages: 2\nPage    1 size:  540 x 720 pts\nPage    1 rot:   90\nPage    1 MediaBox:      0.00     0.00   612.00   792.00\nPage    1 CropBox:      36.00    36.00   576.00   756.00\nPage    2 MediaBox:      0.00     0.00   200.00   300.50\n';
  const p = parsePdfinfoPages(t);
  assert.deepEqual(p[1], { rotation: 90, mediaBox: [0, 0, 612, 792], cropBox: [36, 36, 576, 756] });
  assert.deepEqual(p[2], { rotation: null, mediaBox: [0, 0, 200, 300.5], cropBox: null });
  assert.deepEqual(parsePdfinfoPages('garbage'), {});
  assert.equal(parsePdfinfoPages('Page    1 MediaBox: 0 0 x 5\n')[1].mediaBox, null, 'a non-numeric box is null, not a guess');
});

test('frameOf: the MediaBox size, width and height swapped for 90 / 270; an unknown rotation or a bad box is null', () => {
  assert.deepEqual(frameOf([0, 0, 612, 792], 0), { widthPt: 612, heightPt: 792 });
  assert.deepEqual(frameOf([0, 0, 612, 792], 180), { widthPt: 612, heightPt: 792 });
  assert.deepEqual(frameOf([0, 0, 612, 792], 90), { widthPt: 792, heightPt: 612 });
  assert.deepEqual(frameOf([0, 0, 612, 792], 270), { widthPt: 792, heightPt: 612 });
  assert.deepEqual(frameOf([10, 20, 110, 220], 0), { widthPt: 100, heightPt: 200 }, 'a box with a non-zero origin');
  assert.equal(frameOf([0, 0, 612, 792], 45), null); assert.equal(frameOf(null, 0), null); assert.equal(frameOf([0, 0, 1], 0), null); assert.equal(frameOf([0, 0, 612, 792], null), null);
});

test('parsePdffonts: the fixed-column table cut at the ruler\'s own offsets (a two-word type and a long name survive); no ruler / no rows is []', () => {
  const t = 'name                                 type              encoding         emb sub uni object ID\n------------------------------------ ----------------- ---------------- --- --- --- ---------\nABCDEF+LiberationSans-Bold           CID TrueType      Identity-H       yes yes no       12  0\nHelvetica                            Type 1            Standard         no  no  no        3  0\n';
  assert.deepEqual(parsePdffonts(t), [{ name: 'ABCDEF+LiberationSans-Bold', type: 'CID TrueType', encoding: 'Identity-H', emb: true, sub: true, uni: false }, { name: 'Helvetica', type: 'Type 1', encoding: 'Standard', emb: false, sub: false, uni: false }]);
  assert.deepEqual(parsePdffonts('name type\n'), []); assert.deepEqual(parsePdffonts(''), []);
  assert.deepEqual(parsePdffonts('name                                 type              encoding         emb sub uni object ID\n------------------------------------ ----------------- ---------------- --- --- --- ---------\n'), []);
});

test('parsePdftohtmlXml: pages with their fontspecs and text spans (entities decoded, inner tags stripped); a fontspec on page 1 is referenced by id from page 2 (the caller resolves it); no <page> is null', () => {
  const xml = '<pdf2xml><page number="1" position="absolute" top="0" left="0" height="792" width="612">\n<fontspec id="0" size="24" family="Helvetica" color="#000000"/>\n<text top="75" left="72" width="207" height="22" font="0">Tom &amp; <b>Jerry</b></text>\n</page>\n<page number="2" position="absolute" top="0" left="0" height="612" width="792">\n<text top="55" left="700" width="0" height="22" font="0">again</text>\n</page></pdf2xml>';
  const p = parsePdftohtmlXml(xml);
  assert.deepEqual(p[0], { number: 1, widthPt: 612, heightPt: 792, fonts: [{ id: 0, family: 'Helvetica', size: 24, color: '#000000' }], spans: [{ text: 'Tom & Jerry', fontId: 0, topPt: 75, leftPt: 72, widthPt: 207, heightPt: 22 }] });
  assert.deepEqual([p[1].number, p[1].widthPt, p[1].fonts.length, p[1].spans[0].fontId], [2, 792, 0, 0]);
  assert.equal(parsePdftohtmlXml('<x/>'), null);
});
