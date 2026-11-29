'use strict';

/**
 * GH #442 U3 offline: read_shapes' opt-in `renderOverflow` -- the PLUMBING through
 * readOnce (one render + one bbox extraction for the whole document, re-used for every box;
 * degrades every box to the SAME named gap on a render/bbox failure; untouched when the flag is
 * absent). The GEOMETRY itself (shape-overflow-from-render.cjs) and the bbox PARSER/SPAWN wrapper
 * (pdf-word-bbox.cjs) have their own, separate offline suites -- this file fakes BOTH via `renderDeps`
 * (readOnce's own test seam), so it never calls a real broker or spawns the real pdftotext.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const ANCHOR = 'GH442U3 anchor';
const wsp = ({ cx = 2160000, cy = 900000, paras = ['one', 'two'] } = {}) =>
  `<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="${cx}" cy="${cy}"/></wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:cNvSpPr txBox="1"/><wps:txbx><w:txbxContent>${paras.map(t => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join('')}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></w:drawing></w:r></w:p>`;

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
const rawShape = (over = {}) => ({ index: 0, text: 'one', cx: 2160000, cy: 900000, paragraph: '', previous: ANCHOR, preset: 'rect', fill: null, stroke: null, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, ...over });

async function readShapesWith(shapes, xml, args, renderDeps) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: `<p>${ANCHOR}</p>`, document: { shapes, charts: [] } } }) };
  const source = { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_shapes', args }, 'docx', source, {}, renderDeps);
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result;
}

test('renderOverflow absent (or false): the constant gap, UNCHANGED -- no render/bbox call attempted at all', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one', 'two'] })}</w:body></w:document>`;
  let renderCalls = 0; let bboxCalls = 0;
  const renderDeps = { renderToBytes: async () => { renderCalls += 1; return { ok: true, pdfBytes: Buffer.from('x') }; }, extractWordBoxes: () => { bboxCalls += 1; return { ok: true, pages: [] }; } };
  const res1 = await readShapesWith([rawShape()], xml, undefined, renderDeps);
  const res2 = await readShapesWith([rawShape()], xml, { renderOverflow: false }, renderDeps);
  assert.deepEqual(res1.shapes[0].textbox.overflow, { observable: false, reason: 'no-engine-signal-render-required' });
  assert.deepEqual(res2.shapes[0].textbox.overflow, { observable: false, reason: 'no-engine-signal-render-required' });
  assert.equal(renderCalls, 0); assert.equal(bboxCalls, 0);
});

test('renderOverflow:true -- a successful render+bbox: the render runs ONCE for the whole document (not once per box), and overflowFromRender\'s OWN verdict is carried through, per box, with the box\'s own paragraphs + cx/cy', async () => {
  const xml = `<w:document><w:body>${wsp({ cx: 111, cy: 222, paras: ['one', 'two'] })}${wsp({ cx: 333, cy: 444, paras: ['three'] })}</w:body></w:document>`;
  let renderCalls = 0;
  const seenBoxes = [];
  const renderDeps = {
    renderToBytes: async () => { renderCalls += 1; return { ok: true, pdfBytes: Buffer.from('fake-pdf') }; },
    extractWordBoxes: bytes => { assert.equal(Buffer.isBuffer(bytes), true); return { ok: true, pages: [{ width: 612, height: 792, words: [] }] }; },
    overflowFromRender: (pages, box) => { seenBoxes.push(box); return { observable: true, overflows: box.cxEmu === 111, hiddenWords: [], hiddenLines: [], page: 1 }; },
  };
  const res = await readShapesWith([rawShape({ text: 'one', previous: ANCHOR, cx: 111, cy: 222 }), rawShape({ index: 1, text: 'three', previous: null, cx: 333, cy: 444 })], xml, { renderOverflow: true }, renderDeps);
  assert.equal(renderCalls, 1, 'ONE render for the whole document, reused for every box');
  assert.equal(res.shapes[0].textbox.overflow.overflows, true);
  assert.deepEqual(seenBoxes[0], { paragraphs: ['one', 'two'], cxEmu: 111, cyEmu: 222 });
  assert.equal(res.shapes[1].textbox.overflow.overflows, false);
  assert.deepEqual(seenBoxes[1], { paragraphs: ['three'], cxEmu: 333, cyEmu: 444 });
});

test('renderOverflow:true -- a render failure degrades EVERY box\'s overflow to the SAME named gap, never fails read_shapes, never touches shapeLineProps/shapeGroups', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one'] })}${wsp({ paras: ['two'] })}</w:body></w:document>`;
  const renderDeps = { renderToBytes: async () => ({ ok: false, code: 'SOURCE_NOT_DOCX', reason: 'not a docx' }) };
  const res = await readShapesWith([rawShape({ text: 'one', previous: ANCHOR }), rawShape({ index: 1, text: 'two', previous: null })], xml, { renderOverflow: true }, renderDeps);
  assert.equal(res.shapes[0].textbox.overflow.observable, false);
  assert.match(res.shapes[0].textbox.overflow.reason, /^overflow-render-failed:SOURCE_NOT_DOCX:/);
  assert.equal(res.shapes[1].textbox.overflow.observable, false);
  assert.equal(res.shapes[0].textbox.insetsEmu !== undefined, true, 'the rest of the textbox row is untouched');
});

test('renderOverflow:true -- a render that THROWS is caught and named, never propagated as a read_shapes failure', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one'] })}</w:body></w:document>`;
  const renderDeps = { renderToBytes: async () => { throw new Error('ECONNREFUSED'); } };
  const res = await readShapesWith([rawShape()], xml, { renderOverflow: true }, renderDeps);
  assert.equal(res.shapes[0].textbox.overflow.observable, false);
  assert.match(res.shapes[0].textbox.overflow.reason, /^overflow-render-failed:RENDER_THREW:ECONNREFUSED/);
});

test('renderOverflow:true -- a bbox-extraction failure (render OK, pdftotext fails) is named distinctly from a render failure', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one'] })}</w:body></w:document>`;
  const renderDeps = { renderToBytes: async () => ({ ok: true, pdfBytes: Buffer.from('x') }), extractWordBoxes: () => ({ ok: false, reason: 'pdftotext-exit-1: boom' }) };
  const res = await readShapesWith([rawShape()], xml, { renderOverflow: true }, renderDeps);
  assert.equal(res.shapes[0].textbox.overflow.observable, false);
  assert.equal(res.shapes[0].textbox.overflow.reason, 'overflow-bbox-extraction-failed:pdftotext-exit-1: boom');
});

test('renderOverflow:true -- no renderCtx configured at all: a named gap, no renderToBytes call attempted', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one'] })}</w:body></w:document>`;
  let calls = 0;
  const renderDeps = { renderToBytes: async () => { calls += 1; return { ok: true, pdfBytes: Buffer.from('x') }; } };
  const bound = { readLive: async () => ({ ok: true, payload: { html: `<p>${ANCHOR}</p>`, document: { shapes: [rawShape()], charts: [] } } }) };
  const source = { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) };
  // renderCtx explicitly null (the 6th positional param) -- unlike every other test here, which passes `{}` (truthy)
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_shapes', args: { renderOverflow: true } }, 'docx', source, null, renderDeps);
  assert.equal(r.result.shapes[0].textbox.overflow.reason, 'overflow-render-unavailable:no-render-source-configured');
  assert.equal(calls, 0);
});

test('renderOverflow:true -- a row with NO text box (null) is skipped entirely: no overflowFromRender call for it, the row stays null', async () => {
  const xml = `<w:document><w:body>${wsp({ paras: ['one'] })}<w:p><w:r><w:drawing><wp:extent cx="1" cy="1"/><wps:wsp><wps:bodyPr/></wps:wsp></w:drawing></w:r></w:p></w:body></w:document>`;
  let overflowCalls = 0;
  const renderDeps = { renderToBytes: async () => ({ ok: true, pdfBytes: Buffer.from('x') }), extractWordBoxes: () => ({ ok: true, pages: [] }), overflowFromRender: () => { overflowCalls += 1; return { observable: false, reason: 'unused' }; } };
  const res = await readShapesWith([rawShape({ text: 'one', previous: ANCHOR }), rawShape({ index: 1, text: '', previous: null })], xml, { renderOverflow: true }, renderDeps);
  assert.equal(overflowCalls, 1, 'only the ONE row that actually has a text box');
  assert.equal(res.shapes[1].textbox, null);
});
