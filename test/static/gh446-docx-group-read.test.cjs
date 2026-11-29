'use strict';

/**
 * GH #446 U2 (offline): the drawing-GROUP hierarchy and member identity from the STORED package -- read_shapes' document-level `groups` and read_images' groupShapeImages `groupIndex` / `groupPath`.
 * The fixture is the U1 Word-authored-shape group: top wpg:wgp [wps:wsp A, pic C, nested wpg:grpSp S1 [wps:wsp B]] with a NON-identity chOff / chExt scale at BOTH levels, an ungrouped overlapping wps:wsp, a second
 * group (a table cell), and the degenerate shapes (an unreadable transform, an unclosed member, an unknown member kind).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const gx = require('../../src/adapters/docx/group-stored-xml.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const xf = (off, ext, ch) => `<a:xfrm><a:off x="${off[0]}" y="${off[1]}"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/>${ch ? `<a:chOff x="${ch[0][0]}" y="${ch[0][1]}"/><a:chExt cx="${ch[1][0]}" cy="${ch[1][1]}"/>` : ''}</a:xfrm>`;
const wsp = (id, name, off, ext, txt = '') => `<wps:wsp><wps:cNvPr id="${id}" name="${name}"/><wps:cNvSpPr/><wps:spPr>${xf(off, ext)}</wps:spPr>${txt ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${txt}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` : ''}<wps:bodyPr/></wps:wsp>`;
const pic = (id, name, off, ext) => `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr>${xf(off, ext)}</pic:spPr></pic:pic>`;
const grp = (tag, id, name, frame, inner) => `<wpg:${tag}>${tag === 'grpSp' ? `<wpg:cNvPr id="${id}" name="${name}"/>` : ''}<wpg:cNvGrpSpPr/><wpg:grpSpPr>${frame}</wpg:grpSpPr>${inner}</wpg:${tag}>`;
const inline = (docPr, ext, wgp) => `<w:drawing><wp:inline><wp:extent cx="${ext[0]}" cy="${ext[1]}"/><wp:docPr id="${docPr}" name="G${docPr}"/><a:graphic><a:graphicData>${wgp}</a:graphicData></a:graphic></wp:inline></w:drawing>`;
const TOPFRAME = xf([1000000, 500000], [4000000, 2000000], [[100, 100], [2000, 1000]]);
const S1FRAME = xf([1100, 400], [600, 400], [[0, 0], [300, 200]]);
const group1 = (extra = '') => grp('wgp', 0, '', TOPFRAME, wsp(21, 'G-A', [200, 200], [400, 300], 'hello') + pic(22, 'G-C', [800, 200], [500, 300]) + grp('grpSp', 23, 'G-S1', S1FRAME, wsp(24, 'G-B', [30, 20], [100, 80])) + extra);
const para = (t, run = '') => `<w:p><w:r><w:t>${t}</w:t></w:r>${run ? `<w:r>${run}</w:r>` : ''}</w:p>`;
const doc = body => `<w:document><w:body>${body}<w:sectPr/></w:body></w:document>`;
const DOC = doc(para('witness') + para('group paragraph', inline(20, [4000000, 2000000], group1())) + para('overlap', '<w:drawing><wp:anchor><wp:docPr id="40" name="OV"/><a:graphic><a:graphicData><wps:wsp><wps:cNvPr id="41" name="ov"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>') + `<w:tbl><w:tr><w:tc><w:p><w:r>${inline(50, [100, 100], grp('wgp', 0, '', xf([0, 0], [100, 100], [[0, 0], [100, 100]]), wsp(51, 'T-A', [10, 10], [20, 20])))}</w:r></w:p></w:tc></w:tr></w:tbl>`);

test('storedGroups: the group list in document order with docPr id / name / anchor kind / frame, the member order, kinds, ids, names, the shape text, the nesting', () => {
  const g = gx.storedGroups(DOC).groups;
  assert.equal(g.length, 2);
  const a = g[0];
  assert.equal(a.index, 0); assert.equal(a.docPrId, 20); assert.equal(a.name, 'G20'); assert.equal(a.anchorKind, 'inline'); assert.equal(a.container, 'paragraph'); assert.equal(a.bodyIndex, 1); assert.equal(a.paragraph, 'group paragraph');
  assert.deepEqual(a.ext, { cx: 4000000, cy: 2000000 }); assert.deepEqual(a.transform.chExt, [2000, 1000]);
  assert.deepEqual(a.members.map(m => [m.path, m.kind, m.docPrId, m.name]), [['0', 'shape', 21, 'G-A'], ['1', 'image', 22, 'G-C'], ['2', 'group', 23, 'G-S1']]);
  assert.equal(a.members[0].text, 'hello'); assert.equal(a.members[1].text, null);
  assert.deepEqual(a.members[2].members.map(m => [m.path, m.kind, m.docPrId, m.name]), [['2.0', 'shape', 24, 'G-B']]);
  assert.equal(g[1].container, 'table'); assert.equal(g[1].bodyIndex, 3); assert.equal(g[1].paragraph, null);
});

test('storedGroups: the page rectangles are COMPOSED through both scales (origin = the top group\'s own a:off); the childRect stays in the parent\'s child space; the values are the U1 LIVE Q5 ones', () => {
  const m = gx.storedGroups(DOC).groups[0].members;
  assert.deepEqual(m[0].childRect, { off: [200, 200], ext: [400, 300] }); assert.deepEqual(m[0].pageRect, { off: [1200000, 700000], ext: [800000, 600000] });
  assert.deepEqual(m[2].pageRect, { off: [3000000, 1100000], ext: [1200000, 800000] });
  const b = m[2].members[0]; assert.deepEqual(b.childRect, { off: [30, 20], ext: [100, 80] });
  assert.deepEqual(b.pageRect, { off: [3000000 + 30 * 4000, 1100000 + 20 * 4000], ext: [400000, 320000] });
  assert.deepEqual([b.pageRect.off[0], b.pageRect.off[1]], [3120000, 1180000], 'the U1 LIVE G446-B values');
});

test('storedGroups: RED mutants -- an identity scale gives pageRect = origin + childRect; a fixture WITHOUT the nested group has two members; no group -> []', () => {
  const idn = doc(para('p', inline(1, [100, 100], grp('wgp', 0, '', xf([5, 6], [100, 100], [[0, 0], [100, 100]]), wsp(2, 'x', [10, 20], [30, 40])))));
  assert.deepEqual(gx.storedGroups(idn).groups[0].members[0].pageRect, { off: [15, 26], ext: [30, 40] });
  const flat = DOC.replace(/<wpg:grpSp>[\s\S]*?<\/wpg:grpSp>/, '');
  assert.equal(gx.storedGroups(flat).groups[0].members.length, 2);
  assert.deepEqual(gx.storedGroups(doc(para('none'))).groups, []);
});

test('storedGroups: NAMED gaps -- an unreadable / degenerate transform keeps childRect and nulls pageRect on THAT group only; an unclosed member; an unknown member kind is listed as `other`; no document xml', () => {
  const bad = doc(para('p1', inline(1, [100, 100], grp('wgp', 0, '', '', wsp(2, 'x', [1, 2], [3, 4])))) + para('p2', inline(3, [100, 100], grp('wgp', 0, '', xf([0, 0], [10, 10], [[0, 0], [0, 0]]), wsp(4, 'y', [1, 2], [3, 4])))) + para('p3', inline(5, [100, 100], group1())));
  const g = gx.storedGroups(bad).groups;
  assert.equal(g[0].gap, 'UNOBSERVABLE:group-transform-unreadable'); assert.equal(g[0].members[0].pageRect, null); assert.deepEqual(g[0].members[0].childRect, { off: [1, 2], ext: [3, 4] });
  assert.equal(g[1].gap, 'UNOBSERVABLE:group-transform-unreadable', 'a zero chExt would divide by a maintainer -> a gap, never Infinity');
  assert.equal(g[2].gap, undefined); assert.notEqual(g[2].members[0].pageRect, null, 'a good group is not blinded by its bad neighbours');
  const withOther = doc(para('p', inline(1, [100, 100], grp('wgp', 0, '', TOPFRAME, wsp(2, 'a', [200, 200], [10, 10]) + '<wpg:graphicFrame><a:graphic/></wpg:graphicFrame>'))));
  assert.deepEqual(gx.storedGroups(withOther).groups[0].members.map(m => m.kind), ['shape', 'other']);
  const unclosed = doc(para('p', inline(1, [100, 100], grp('wgp', 0, '', TOPFRAME, '<wps:wsp><wps:cNvPr id="2" name="a"/>'))));
  assert.equal(gx.storedGroups(unclosed).groups[0].gap, 'UNOBSERVABLE:group-structure-unparseable');
  assert.match(gx.storedGroups(null).gap, /^UNOBSERVABLE:group-stored-read-unavailable/);
});

test('bodyElements: top-level body order counts paragraphs, tables and block sdts; text-box paragraphs inside a drawing are NOT top-level; a self-closing paragraph counts', () => {
  const x = doc('<w:p/>' + para('a', '<w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>in</w:t></w:r></w:p></w:txbxContent></wps:txbx></w:drawing>') + '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>');
  assert.deepEqual(gx.bodyElements(x).map(e => e[2]), ['w:p', 'w:p', 'w:tbl', 'w:sdt']);
});

test('attachGroupPaths: a body group-child image row is joined by body index + paragraph text + the raw-spTree position, ONLY when the stored member there is an image; every other case is a NAMED gap', () => {
  const st = gx.storedGroups(DOC);
  const row = (o = {}) => ({ part: 'body', paragraphIndex: 1, paragraph: 'group paragraph', groupChildIndex: 1, ...o });
  const [ok] = gx.attachGroupPaths([row()], st); assert.equal(ok.groupIndex, 0); assert.equal(ok.groupPath, '1'); assert.equal(ok.groupPathGap, null); assert.equal(ok.groupChildIndex, 1, 'the #485 key is untouched');
  const gap = r => gx.attachGroupPaths([r], st)[0].groupPathGap;
  assert.match(gap(row({ groupChildIndex: 0 })), /not-an-image/, 'the stored member at 0 is a shape');
  assert.match(gap(row({ groupChildIndex: 9 })), /not-an-image/);
  assert.match(gap(row({ paragraphIndex: 0 })), /no-stored-group-at-that-paragraph/);
  assert.match(gap(row({ paragraph: 'other text' })), /paragraph-text-differs/);
  assert.match(gap(row({ part: 'header:1:default' })), /not-a-top-level-body-paragraph/); assert.match(gap(row({ paragraphIndex: null })), /not-a-top-level-body-paragraph/);
  assert.match(gap(row({ groupChildIndex: null })), /no-group-child-index/);
  assert.match(gx.attachGroupPaths([row()], null)[0].groupPathGap, /stored-groups-unavailable/);
  const two = gx.storedGroups(doc(para('p', inline(1, [100, 100], group1()) + inline(2, [100, 100], group1()))));
  assert.match(gx.attachGroupPaths([row({ paragraphIndex: 0, paragraph: 'p' })], two)[0].groupPathGap, /several-stored-groups/);
  assert.equal(gx.attachGroupPaths('x', st), 'x');
});

// ---- the real read pipeline --------------------------------------------------------------------------------------------------------------------------
const pkgOf = xml => writeZipEntries(new Map([['word/document.xml', Buffer.from(xml, 'utf8')]]));
async function readOp(operation, live, source) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: '<p>x</p>', document: live } }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation }, 'docx', source); assert.equal(r.ok, true, JSON.stringify(r)); return r.result;
}
const rawShape = (over = {}) => ({ index: 0, text: '', cx: 100, cy: 50, paragraph: 'overlap', previous: null, preset: 'rect', fill: { type: 'noFill' }, stroke: null, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, ...over });

test('read_shapes (real pipeline): `groups` is additive and document-level; the shape rows are unchanged; a failed stored read leaves ONE named gap and never fails the live list', async () => {
  const ok = await readOp('read_shapes', { shapes: [rawShape()], charts: [] }, { readPackage: async () => ({ ok: true, bytes: pkgOf(DOC) }) });
  assert.equal(ok.groups.length, 2); assert.equal(ok.groups[0].members[2].members[0].name, 'G-B'); assert.equal(ok.shapes.length, 1); assert.equal(ok.shapes[0].paragraph, 'overlap');
  const noSrc = await readOp('read_shapes', { shapes: [rawShape()], charts: [] }, undefined);
  assert.equal(noSrc.groups, null); assert.match(noSrc.groupsGap, /^UNOBSERVABLE:group-stored-read-unavailable:no-broker-package-source/); assert.equal(noSrc.shapes.length, 1);
  const bad = await readOp('read_shapes', { shapes: [rawShape()], charts: [] }, { readPackage: async () => ({ ok: false, detail: 'denied' }) });
  assert.match(bad.groupsGap, /denied/);
  const none = await readOp('read_shapes', { shapes: [rawShape()], charts: [] }, { readPackage: async () => ({ ok: true, bytes: pkgOf(doc(para('none'))) }) });
  assert.deepEqual(none.groups, []);
});

test('read_images (real pipeline): groupShapeImages rows gain groupIndex / groupPath from the SAME stored document; images[] and the #485 groupChildIndex are untouched', async () => {
  const live = { images: [], groupShapeImages: [{ part: 'body', paragraphIndex: 1, paragraph: 'group paragraph', groupChildIndex: 1, descr: null, title: null, cx: 500, cy: 300, drawingType: null, wrapType: null, json: null }], charts: [] };
  const res = await readOp('read_images', live, { readPackage: async () => ({ ok: true, bytes: pkgOf(DOC) }) });
  assert.equal(res.groupShapeImages.length, 1); assert.equal(res.groupShapeImages[0].groupPath, '1'); assert.equal(res.groupShapeImages[0].groupIndex, 0); assert.equal(res.groupShapeImages[0].groupChildIndex, 1);
});

// ---- round 2: the stored shape scan of the textbox / line join skips the members of a group ------------------------------------------------------------------
const tb = require('../../src/adapters/docx/textbox-stored-xml.cjs');
const ungrouped = `<w:drawing><wp:anchor><wp:extent cx="1500000" cy="900000"/><wp:docPr id="40" name="OV"/><a:graphic><a:graphicData><wps:wsp><wps:cNvPr id="41" name="ov"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1500000" cy="900000"/></a:xfrm><a:ln><a:prstDash val="dash"/></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>outside</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`;
test('round 2 (RED on the base): a document with a GROUP and an ungrouped shape -- the stored scan counts ONE box (the group members are not boxes), the textbox / line join RECONCILES with live=1, and the OUTSIDE shape keeps its dash and text box', () => {
  const x = doc(para('g', inline(20, [4000000, 2000000], group1())) + para('o', ungrouped));
  const st = tb.storedTextBoxes(x); assert.equal(st.boxes.length, 1);
  const j = tb.attachTextBoxes([{ text: 'outside', widthEmu: 1500000, heightEmu: 900000 }], st);
  assert.equal(j.reconciled, true, j.reason); assert.equal(j.lines[0].dash, 'dash'); assert.deepEqual(j.textboxes[0].paragraphs, ['outside']);
  const only = tb.storedTextBoxes(doc(para('g', inline(20, [4000000, 2000000], group1())))); assert.equal(only.boxes.length, 0);
  assert.equal(tb.storedTextBoxes(doc(para('o', ungrouped) + para('o2', ungrouped))).boxes.length, 2, 'ungrouped shapes are still all counted');
});

test('round 2 (the real read_shapes pipeline): the outside shape\'s textbox / dash are NOT gaps on a document with a group', async () => {
  const x = doc(para('g', inline(20, [4000000, 2000000], group1())) + para('o', ungrouped));
  const res = await readOp('read_shapes', { shapes: [rawShape({ text: 'outside', cx: 1500000, cy: 900000, paragraph: 'o' })], charts: [] }, { readPackage: async () => ({ ok: true, bytes: pkgOf(x) }) });
  assert.equal(typeof res.shapes[0].textbox, 'object'); assert.deepEqual(res.shapes[0].textbox.paragraphs, ['outside']);
  assert.ok(!JSON.stringify(res.shapes[0]).includes('shape-count-differs'), JSON.stringify(res.shapes[0]));
  assert.equal(res.groups.length, 1);
});
