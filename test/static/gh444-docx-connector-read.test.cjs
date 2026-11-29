'use strict';

/**
 * GH #444 U2 (offline): read_shapes' line / straight-connector rows gain `endpoints` (begin / end in EMU + the frame), `rotation` (degrees) and `connection` (the STORED a:stCxn / a:endCxn resolved to the
 * shape they point to) -- all from the STORED package (the engine does not see the attachment, GH #444 U1 LIVE), on the SAME reconciled join as the dash / flips. An inline or align-positioned shape has no
 * numeric frame origin -> a NAMED gap, never an invented one; a dangling / ambiguous id is NAMED, never guessed.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const tb = require('../../src/adapters/docx/textbox-stored-xml.cjs');
const cs = require('../../src/adapters/docx/connector-stored.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const ANCHOR = 'GH444 anchor';
const MM = 36000;

/** one stored drawing: a text box (txt) or a shape; xfrm { rot, flipH, flipV, off, ext }, frame ('inline' | anchor with posH / posV { relativeFrom, posOffset | align }), cnx { st, end } -> wps:cNvCnPr */
function drawing({ id, prst = 'straightConnector1', txt = null, xfrm = {}, frame = 'inline', posH, posV, cnx = null, cNvPrId = null }) {
  const ext = xfrm.ext || { cx: 100, cy: 50 }; const off = xfrm.off || { x: 0, y: 0 };
  const attrs = `${xfrm.rot !== undefined ? ` rot="${xfrm.rot}"` : ''}${xfrm.flipH !== undefined ? ` flipH="${xfrm.flipH}"` : ''}${xfrm.flipV !== undefined ? ` flipV="${xfrm.flipV}"` : ''}`;
  const pos = (axis, p) => `<wp:position${axis} relativeFrom="${p.relativeFrom}">${p.align !== undefined ? `<wp:align>${p.align}</wp:align>` : `<wp:posOffset>${p.posOffset}</wp:posOffset>`}</wp:position${axis}>`;
  const wrapper = frame === 'inline' ? `<wp:inline><wp:extent cx="${ext.cx}" cy="${ext.cy}"/></wp:inline>` : `<wp:anchor>${pos('H', posH)}${pos('V', posV)}<wp:extent cx="${ext.cx}" cy="${ext.cy}"/></wp:anchor>`;
  const shell = cnx ? `<wps:cNvCnPr>${cnx.st ? `<a:stCxn id="${cnx.st.id}" idx="${cnx.st.idx}"/>` : ''}${cnx.end ? `<a:endCxn id="${cnx.end.id}" idx="${cnx.end.idx}"/>` : ''}</wps:cNvCnPr>` : '<wps:cNvSpPr/>';
  return `<w:p><w:r><w:drawing>${wrapper}<wp:docPr id="${id}" name="Shape ${id}"/><a:graphic><a:graphicData><wps:wsp>${cNvPrId !== null ? `<wps:cNvPr id="${cNvPrId}" name="inner"/>` : ''}${shell}<wps:spPr><a:xfrm${attrs}><a:off x="${off.x}" y="${off.y}"/><a:ext cx="${ext.cx}" cy="${ext.cy}"/></a:xfrm><a:prstGeom prst="${prst}"/></wps:spPr>${txt !== null ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${txt}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` : ''}</wps:wsp></a:graphicData></a:graphic></w:drawing></w:r></w:p>`;
}
const page = (x, y) => ({ frame: 'anchor', posH: { relativeFrom: 'page', posOffset: x }, posV: { relativeFrom: 'page', posOffset: y } });
const stored = (...ds) => tb.storedTextBoxes(`<w:document><w:body>${ds.join('')}</w:body></w:document>`);
const liveFor = s => s.boxes.map(b => ({ text: b.hasTextBox && b.paragraphs.length ? b.paragraphs[0] : '', widthEmu: b.cx, heightEmu: b.cy }));
const linesOf = (...ds) => { const s = stored(...ds); const r = tb.attachTextBoxes(liveFor(s), s); assert.equal(r.reconciled, true, r.reason); return r.lines; };

// ---- endpoints -----------------------------------------------------------------------------------------

test('endpoints: the begin / end point in EMU from the stored xfrm + the page frame -- no flip, flipH, flipV, both, and a 90-degree rotation about the box centre', () => {
  const at = xfrm => linesOf(drawing({ id: 1, xfrm, ...page(1000, 2000) }))[0];
  const p = at({}); assert.deepEqual(p.endpoints, { begin: { xEmu: 1000, yEmu: 2000 }, end: { xEmu: 1100, yEmu: 2050 }, frame: { h: 'page', v: 'page' } });
  assert.deepEqual(at({ flipH: 1 }).endpoints.begin, { xEmu: 1100, yEmu: 2000 }); assert.deepEqual(at({ flipH: 1 }).endpoints.end, { xEmu: 1000, yEmu: 2050 });
  assert.deepEqual(at({ flipV: 1 }).endpoints.begin, { xEmu: 1000, yEmu: 2050 }); assert.deepEqual(at({ flipV: 1 }).endpoints.end, { xEmu: 1100, yEmu: 2000 });
  const hv = at({ flipH: 1, flipV: 1 }); assert.deepEqual([hv.endpoints.begin, hv.endpoints.end], [{ xEmu: 1100, yEmu: 2050 }, { xEmu: 1000, yEmu: 2000 }]);
  const r = at({ rot: 5400000 }); assert.deepEqual([r.endpoints.begin, r.endpoints.end], [{ xEmu: 1075, yEmu: 1975 }, { xEmu: 1025, yEmu: 2075 }]); assert.equal(r.rotation, 90);
  const off = at({ off: { x: 5, y: 7 } }); assert.deepEqual(off.endpoints.begin, { xEmu: 1005, yEmu: 2007 });
  assert.equal(p.rotation, null, 'no a:xfrm rot stored -> null, never an invented 0');
});

test('endpoints: an INLINE or an align-positioned line has NO numeric origin -> a NAMED gap (never an invented one); the rotation and the connection are still read; a non-line shape carries none of the three fields', () => {
  const inl = linesOf(drawing({ id: 1, xfrm: { rot: 5400000 } }))[0];
  assert.equal(inl.endpoints, 'UNOBSERVABLE:endpoints-inline-no-frame-origin'); assert.equal(inl.rotation, 90); assert.equal(inl.connection.kind, 'DETACHED');
  const al = linesOf(drawing({ id: 1, frame: 'anchor', posH: { relativeFrom: 'page', align: 'center' }, posV: { relativeFrom: 'page', posOffset: 5 } }))[0];
  assert.equal(al.endpoints, 'UNOBSERVABLE:endpoints-position-by-align-or-unreadable');
  const rect = linesOf(drawing({ id: 1, prst: 'rect', txt: 'box', ...page(1, 2) }))[0];
  assert.equal(rect.endpoints, undefined); assert.equal(rect.connection, undefined); assert.equal(rect.rotation, undefined); assert.equal(rect.dash, null);
  const plainLine = linesOf(drawing({ id: 1, prst: 'line', ...page(10, 20) }))[0];
  assert.deepEqual(plainLine.endpoints.begin, { xEmu: 10, yEmu: 20 }, 'the `line` preset too');
});

// ---- the attachment topology --------------------------------------------------------------------------

test('connection: ATTACHED-BOTH (each end resolved to the INDEX and TEXT of the shape it points to, through the docPr id), HALF-ATTACHED, DETACHED -- the stored idx is kept', () => {
  const ls = linesOf(
    drawing({ id: 7, prst: 'rect', txt: 'target A', ...page(0, 0) }), drawing({ id: 8, prst: 'rect', txt: 'target B', ...page(1, 1) }),
    drawing({ id: 11, cnx: { st: { id: 7, idx: 3 }, end: { id: 8, idx: 1 } }, ...page(5, 5) }), drawing({ id: 12, cnx: { st: { id: 7, idx: 3 } }, ...page(6, 6) }), drawing({ id: 13, ...page(7, 7) }));
  const both = ls[2].connection;
  assert.equal(both.kind, 'ATTACHED-BOTH'); assert.deepEqual(both.start, { idx: 3, targetIndex: 0, targetText: 'target A', resolution: 'docPr' }); assert.deepEqual(both.end, { idx: 1, targetIndex: 1, targetText: 'target B', resolution: 'docPr' }); assert.deepEqual(both.dangling, []);
  const half = ls[3].connection; assert.equal(half.kind, 'HALF-ATTACHED'); assert.equal(half.start.targetIndex, 0); assert.equal(half.end, null);
  const none = ls[4].connection; assert.deepEqual([none.kind, none.start, none.end, none.dangling], ['DETACHED', null, null, []]);
  assert.equal(ls[0].connection, undefined, 'the target is a rect: no connection field');
});

test('connection: a DANGLING id (no shape owns it) and an AMBIGUOUS one (a docPr id of one shape = a cNvPr id of another) are NAMED, with no target guessed; a cNvPr-only match resolves as cNvPr', () => {
  const ls = linesOf(
    drawing({ id: 7, prst: 'rect', txt: 'A', ...page(0, 0) }), drawing({ id: 8, prst: 'rect', txt: 'B', cNvPrId: 7, ...page(1, 1) }), drawing({ id: 9, prst: 'rect', txt: 'C', cNvPrId: 70, ...page(2, 2) }),
    drawing({ id: 20, cnx: { st: { id: 99999, idx: 1 }, end: { id: 7, idx: 2 } }, ...page(5, 5) }), drawing({ id: 21, cnx: { st: { id: 70, idx: 1 } }, ...page(6, 6) }));
  const c = ls[3].connection;
  assert.deepEqual(c.start, { idx: 1, targetIndex: null, targetText: null, resolution: 'DANGLING' }); assert.deepEqual(c.dangling, [{ end: 'start', id: 99999 }]);
  assert.equal(c.end.resolution, 'AMBIGUOUS'); assert.equal(c.end.targetIndex, null); assert.equal(c.end.targetText, null); assert.deepEqual(c.end.candidates, [0, 1]);
  assert.deepEqual(ls[4].connection.start, { idx: 1, targetIndex: 2, targetText: 'C', resolution: 'cNvPr' });
});

// ---- the join, the gaps, the pipeline ---------------------------------------------------------------

test('attachTextBoxes: a row whose live extent differs (a line) gaps ITS endpoints / rotation / connection with the named row gap; the other rows keep theirs', () => {
  const s = stored(drawing({ id: 1, ...page(10, 20) }), drawing({ id: 2, xfrm: { ext: { cx: 100, cy: 100 } }, ...page(30, 40) }));
  const live = [{ text: '', widthEmu: 100, heightEmu: 50 }, { text: '', widthEmu: 100, heightEmu: 0 }];
  const r = tb.attachTextBoxes(live, s);
  assert.equal(r.reconciled, true); assert.deepEqual(r.lines[0].endpoints.begin, { xEmu: 10, yEmu: 20 });
  assert.match(String(r.lines[1]), /^UNOBSERVABLE:line-stored-row-extent-differs:/);
});

function buildStoredZip(entries) {
  const locals = []; const centrals = []; let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8'); const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(data.length, 22); local.writeUInt16LE(nameBuf.length, 26);
    const le = Buffer.concat([local, nameBuf, data]); locals.push(le);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt32LE(data.length, 20); c.writeUInt16LE(nameBuf.length, 28); c.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([c, nameBuf])); offset += le.length;
  }
  const lb = Buffer.concat(locals); const cb = Buffer.concat(centrals); const e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(entries.length, 10); e.writeUInt32LE(cb.length, 12); e.writeUInt32LE(lb.length, 16);
  return Buffer.concat([lb, cb, e]);
}
const pkgOf = xml => buildStoredZip([['word/document.xml', Buffer.from(xml, 'utf8')]]);
const rawRow = (over = {}) => ({ index: 0, text: '', cx: 100, cy: 50, paragraph: '', previous: ANCHOR, preset: 'straightConnector1', fill: { type: 'noFill' }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, ...over });
async function readShapes(shapes, source) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: `<p>${ANCHOR}</p>`, document: { shapes, charts: [] } } }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_shapes' }, 'docx', source);
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result;
}

test('read_shapes (real pipeline): a connector row carries endpoints / rotation / connection from the stored package; a text-box row and the earlier fields are untouched', async () => {
  const xml = `<w:document><w:body>${drawing({ id: 7, prst: 'rect', txt: 'target A', xfrm: { ext: { cx: 360000, cy: 360000 } }, ...page(0, 0) })}${drawing({ id: 11, xfrm: { rot: 5400000, flipH: 1 }, cnx: { st: { id: 7, idx: 3 } }, ...page(1000, 2000) })}</w:body></w:document>`;
  const res = await readShapes([rawRow({ preset: 'rect', text: 'target A', cx: 360000, cy: 360000 }), rawRow({ index: 1, cx: 100, cy: 50 })], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.equal(res.shapes[1].rotation, 90); assert.equal(res.shapes[1].endpoints.frame.h, 'page'); assert.equal(res.shapes[1].connection.kind, 'HALF-ATTACHED'); assert.equal(res.shapes[1].connection.start.targetText, 'target A');
  assert.equal(res.shapes[1].stroke.widthEmu, 19050); assert.equal(res.shapes[1].flipH, true);
  assert.equal(res.shapes[0].endpoints, undefined); assert.equal(res.shapes[0].connection, undefined); assert.equal(res.shapes[0].textbox.paragraphs[0], 'target A');
});

test('read_shapes: no package / an unreconciled join -> the three fields are ONE named gap on every LINE row (the live fields still returned); a gapped row keeps its named row gap', async () => {
  const a = await readShapes([rawRow()], null);
  assert.match(String(a.shapes[0].endpoints), /^UNOBSERVABLE:line-stored-read-unavailable:/); assert.match(String(a.shapes[0].rotation), /^UNOBSERVABLE:line-stored-read-unavailable:/); assert.match(String(a.shapes[0].connection), /^UNOBSERVABLE:line-stored-read-unavailable:/);
  assert.equal(a.shapes[0].stroke.widthEmu, 19050);
  const row = await readShapes([rawRow({ cy: 0 })], { readPackage: async () => ({ ok: true, bytes: pkgOf(`<w:document><w:body>${drawing({ id: 1, xfrm: { ext: { cx: 100, cy: 100 } }, ...page(1, 1) })}</w:body></w:document>`) }) });
  assert.match(String(row.shapes[0].endpoints), /^UNOBSERVABLE:line-stored-row-extent-differs:/); assert.match(String(row.shapes[0].connection), /^UNOBSERVABLE:line-stored-row-extent-differs:/);
  const rect = await readShapes([rawRow({ preset: 'rect', text: 'x' })], null);
  assert.equal(rect.shapes[0].endpoints, undefined, 'a non-line row is not given the fields even when the read is unavailable');
});

test('the tool description says it: the endpoints / rotation / connection fields, that the engine does not see the attachment and drops it when it saves', () => {
  // R2: the docx_read operation catalogue moved verbatim from read-tools.cjs to docx-read-contract.cjs (its entries now one level shallower)
  const src = require('node:fs').readFileSync(require.resolve('../../src/server/docx-read-contract.cjs'), 'utf8');
  const line = src.split('\n').find(l => l.startsWith('  read_shapes: {'));
  assert.match(line, /GH #444 U2[^']*endpoints/); assert.match(line, /does not see the attachment/); assert.match(line, /drops it/);
});
